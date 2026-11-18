/* Runs in WhatsApp's page world. Read-only group enumeration; optional read-only history loading.
   No DOM clicking, scrolling, network exfiltration or message sending. */
(()=>{'use strict';
 const CH='WA_GROUP_XLSX_V11';
 if(window.__waGroupXlsxBridgeV11)return; window.__waGroupXlsxBridgeV11=true;
 const str=v=>typeof v==='string'?v:'';
 const wid=v=>{if(!v)return '';if(typeof v==='string')return v;
   for(const k of ['_serialized','$1','serialized'])if(typeof v[k]==='string')return v[k];
   try{let t=v.toString?.();if(typeof t==='string'&&(/@g\.us|@c\.us|@lid|@s\.whatsapp\.net/.test(t)))return t}catch(e){};
   return v.user&&v.server?String(v.user)+'@'+String(v.server):'';
 };
 const groupId=c=>wid(c?.id);
 const title=c=>str(c?.name)||str(c?.formattedTitle)||str(c?.contact?.name)||groupId(c);
 // WhatsApp Web changes its internal module wrappers between builds. Read the smallest
 // possible chat collection and keep a precise diagnostic if it is unavailable.
 function collectionArray(col){
   if(!col) return null;
   try {if(typeof col.getModelsArray==='function'){const v=col.getModelsArray();if(Array.isArray(v))return v}}catch(e){}
   for(const key of ['models','_models','data']){
     const v=col[key];
     if(Array.isArray(v))return v;
     if(v instanceof Map)return [...v.values()];
   }
   return null;
 }
 function getStore(){
   const sources=[];
   if(typeof window.require==='function'){
     try{sources.push(window.require('WAWebCollections'))}catch(e){}
   }
   sources.push(window.Store,window.WWebJS?.Store);
   for(const s of sources)if(s?.Chat && collectionArray(s.Chat)!==null)return s;
   const details='require='+Boolean(window.require)+', Store='+Boolean(window.Store)+', app='+Boolean(document.getElementById('app'));
   throw new Error('WhatsApp group database not accessible ('+details+'). The page may be loading or its internal API changed.');
 }
 function listGroups(){
   const s=getStore();const all=collectionArray(s.Chat)||[];
   // Chat.name can retain an old label after the group subject has changed.
   const syncName=c=>str((s.GroupMetadata?.get?.(c.id)||s.WAWebGroupMetadataCollection?.get?.(c.id)||c.groupMetadata)?.subject)||str(c.formattedTitle)||title(c);
   const groups=all.filter(c=>groupId(c).endsWith('@g.us')).map(c=>({id:groupId(c),name:syncName(c),archived:!!(c.archive||c.archived||c.isArchived)}))
     .filter(g=>g.name).sort((a,b)=>a.name.localeCompare(b.name));
   return {groups,totalChats:all.length,source:'WhatsApp cached chat collection'};
 }
 function contactMap(s){const m=new Map();try{for(const c of (collectionArray(s.Contact)||[]))m.set(wid(c.id),c)}catch(e){}return m}
 function field(c,k){return typeof c?.[k]==='string'?c[k]:''}
 // A WhatsApp @lid identifier is NOT a phone number. Do not fabricate a number from it.
 // Group messages must be attributed to their actual participant, not the group itself.
 function authorOf(msg,contacts){
   const from=wid(msg.from);
   const userId=wid(msg.author)||wid(msg.id?.participant)||(from.endsWith('@g.us')?'':from);
   const c=contacts.get(userId)||{};
   const phoneJid=/@(?:c\.us|s\.whatsapp\.net)$/.test(userId);
   const pure=userId.split('@')[0];
   const phone=phoneJid&&/^\d{10,15}$/.test(pure)?'+'+pure:'';
   return {senderId:userId,phone,formatted:field(c,'name')||field(c,'formattedName')||field(c,'pushname'),display:field(c,'pushname')||field(c,'name')||field(c,'formattedName')};
 }
 const pad=n=>String(n).padStart(2,'0');
 function formatDate(seconds){const d=new Date(seconds*1000);
   return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
 }
 function messages(chat){return collectionArray(chat.msgs)||[]}
 function rowOf(m,contacts){if(!m||!Number.isFinite(Number(m.t)))return null;
   const kind=str(m.type).toLowerCase();
   if(kind==='e2e_notification'||kind==='gp2'||kind==='notification'||kind==='protocol')return null;
   const person=authorOf(m,contacts);
   const isLocation=['location','live_location'].includes(kind);
   const isImage=kind==='image';
   const body=isLocation?'[Unsupported message type: location]':isImage?'【IMAGE】':str(m.body)||str(m.caption)||'';
   let id=wid(m.id);if(!id&&m.id){id=str(m.id._serialized)||str(m.id.$1)}
   return {dateTime:formatDate(Number(m.t)),timestamp:Number(m.t),type:isLocation?'location':isImage?'image':'text',body,id,
     mediaIdentity:isImage?globalThis.WAMediaIdentity?.inspect(m).kind:undefined,
     senderId:person.senderId,phone:person.phone,formatted:person.formatted,display:person.display};
 }
 function hasFrom(ts,from){return new Date(ts*1000)<new Date(from+'T00:00:00')}
 function inRange(ts,from,to){const d=new Date(ts*1000);return d>=new Date(from+'T00:00:00')&&d<=new Date(to+'T23:59:59')}
 async function exportGroup(args){
   const store=getStore();const all=collectionArray(store.Chat)||[];
   const chat=all.find(c=>groupId(c)===args.id);
   if(!chat)throw Error('This group is not in WhatsApp cached records. Re-sync and retry.');
   const cMap=contactMap(store), seen=new Map(), noIdRows=[];
   const seenNoIdObjects=new WeakSet();
   let repeatedIds=0;
   const types=args.types||{};
   // Deduplicate only when the exact WhatsApp Message Id matches. NO TIME-GAP RULES.
   // Never merge two messages just because the body or timestamp is identical.
   const addMessage=m=>{
      const ts=Number(m?.t||0);
      if(!ts||!inRange(ts,args.from,args.to))return;
      const r=rowOf(m,cMap);if(!r||!types[r.type])return;
      if(r.id){if(seen.has(r.id)){repeatedIds++;return}seen.set(r.id,r);return}
      // Without a message ID identity cannot be verified. Keep the record, rather
      // than inventing a duplicate rule, and flag it in the export diagnostics.
      if(m&&typeof m==='object'){
        if(seenNoIdObjects.has(m))return;
        seenNoIdObjects.add(m);
      }
      noIdRows.push(r);
   };
   const collect=()=>{let oldest=Infinity,allM=messages(chat);
    for(const m of allM){const ts=Number(m?.t||0);if(ts)oldest=Math.min(oldest,ts);addMessage(m)}
    return {oldest,count:allM.length};
   };
   let {oldest,count}=collect(),iterations=0,finished=false,stopReason='';
   // Stops once a record before the chosen start date has been reached.
   if(oldest<Infinity&&hasFrom(oldest,args.from)){finished=true;stopReason='Reached start-date boundary'}
   if(!finished){
      let loader;
      try{loader=window.require?.('WAWebChatLoadMessages')?.loadEarlierMsgs}catch(e){}
      if(typeof loader!=='function'){
         stopReason='Only WhatsApp-cached messages available; older-message loader unavailable';
      }else{
         let stagnant=0;
         while(!finished&&iterations<140){
           iterations++;
           let older=[];
           try{older=await loader({chat})}catch(e){stopReason='Older-message loading failed: '+(e.message||String(e));break}
           // In some builds loaded items are not appended to chat.msgs; include them directly.
           if(Array.isArray(older))for(const m of older)addMessage(m);
           const prev=oldest; ({oldest,count}=collect());
           if(Array.isArray(older))for(const m of older){const ts=Number(m?.t||0);if(ts)oldest=Math.min(oldest,ts)}
           if(oldest<Infinity&&hasFrom(oldest,args.from)){finished=true;stopReason='Reached start-date boundary';break}
           if(!Array.isArray(older)){stopReason='Unexpected history response; completeness not verified';break}
           if(!older.length&&oldest>=prev){finished=true;stopReason='WhatsApp returned no older messages';break}
           if(oldest>=prev){stagnant++;if(stagnant>=3){stopReason='WhatsApp did not advance to older messages';break}}
           else stagnant=0;
         }
         if(!finished&&!stopReason)stopReason='History batch limit reached; completeness not verified';
      }
   }
   return {groupId:args.id,name:title(chat),complete:finished,reason:stopReason,iterations,
      mediaProtocolVersion:globalThis.WAMediaIdentity?1:0,
      identityAudit:{uniqueMessageIds:seen.size,repeatedMessageIds:repeatedIds,missingMessageIds:noIdRows.length},
      rows:[...seen.values(),...noIdRows].sort((a,b)=>a.timestamp-b.timestamp)};
 }
 window.addEventListener('message',async e=>{
   if(e.source!==window||e.origin!==location.origin||e.data?.channel!==CH||e.data?.kind!=='request')return;
   const {id,action,args}=e.data;let response;
   try{
     if(action==='LIST')response={ok:true,...listGroups()};
     else if(action==='GROUP_DIAGNOSTIC'){
       if(!globalThis.WAGroupSyncDiagnostic)throw Error('Reload extension and refresh WhatsApp Web to enable sync diagnostics.');
       const report=globalThis.WAGroupSyncDiagnostic.collect();
       report.bridgeResponses=[{ok:true,...listGroups()}];
       response={ok:true,report};
     }
     else if(action==='EXPORT')response={ok:true,...await exportGroup(args||{})};
     else response={ok:false,error:'Unsupported action'};
   }catch(err){response={ok:false,error:err?.message||String(err)}}
   window.postMessage({channel:CH,kind:'response',id,...response},location.origin);
 });
})();
