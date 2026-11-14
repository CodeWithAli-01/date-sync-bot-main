/* Paste in WhatsApp Web Console. Cached metadata only, no messages sent,
 * no history loading, no media bytes, bodies, URLs or encryption keys exported.
 * Target: Kiran's 13 Nov case, to compare native metadata with the known 9 photos.
 */
(() => {
  'use strict';
  if(location.hostname!=='web.whatsapp.com')throw Error('Open WhatsApp Web first.');
  const get=(o,k)=>{try{return o?.[k]}catch{return undefined}};
  const id=x=>typeof x==='string'?x:get(x,'_serialized')||get(x,'serialized')||get(x,'id')||'';
  const scalar=x=>['string','number','boolean'].includes(typeof x)?x:null;
  const array=c=>{
    try{const a=c?.getModelsArray?.();if(Array.isArray(a))return a}catch{}
    for(const k of ['models','_models','data']){if(Array.isArray(c?.[k]))return c[k];if(c?.[k] instanceof Map)return [...c[k].values()]}
    return [];
  };
  let store;try{store=window.require?.('WAWebCollections')}catch{}
  store=store?.Chat?store:window.Store||window.WWebJS?.Store;
  if(!store?.Chat)throw Error('WhatsApp cached collections unavailable.');
  const chat=array(store.Chat).find(c=>id(c.id)==='120363428291662798@g.us');
  if(!chat)throw Error('Known group missing from cache.');
  const records=array(chat.msgs).filter(m=>{
    const d=new Date(Number(m.t)*1000);
    return m.type==='image'&&d.getFullYear()===2026&&d.getMonth()===10&&d.getDate()===13;
  }).map(m=>{
    const roots=[['model',m],['attributes',get(m,'attributes')],['data',get(m,'_data')],['mediaData',get(m,'mediaData')]].filter(([,r])=>r);
    const metadata=roots.map(([name,r])=>{
      const association=a=>a?{associationType:scalar(get(a,'associationType')),parentMessageKey:id(get(a,'parentMessageKey'))||null}:null;
      const context=get(r,'contextInfo'),msgContext=get(r,'messageContextInfo'),imageContext=get(get(r,'imageMessage'),'contextInfo');
      return {source:name,fieldNames:Object.keys(r),pairedMediaType:scalar(get(r,'pairedMediaType')),contextPairedMediaType:scalar(get(context,'pairedMediaType')),imageContextPairedMediaType:scalar(get(imageContext,'pairedMediaType')),
        association:association(get(r,'messageAssociation')),messageContextAssociation:association(get(msgContext,'messageAssociation')),
        contextFieldNames:context?Object.keys(context):[],messageContextFieldNames:msgContext?Object.keys(msgContext):[],
        invis:scalar(get(r,'invis')),isVisible:scalar(get(r,'isVisible')),isUserCreatedType:scalar(get(r,'isUserCreatedType')),isUnsentMedia:scalar(get(r,'isUnsentMedia'))};
    });
    return {id:id(m.id),coreId:scalar(get(m.id,'id')),timestamp:Number(m.t),metadata};
  });
  const report={version:1,groupId:id(chat.id),date:'2026-11-13',generatedAt:new Date().toISOString(),records,note:'Field names plus explicitly allowed metadata only. Native field presence must be checked before activating generic HD-child filtering.'};
  if(!records.length)throw Error('No cached 13 Nov image records. Open the date in chat, then run again.');
  const a=document.createElement('a'),url=URL.createObjectURL(new Blob([JSON.stringify(report,null,2)],{type:'application/json'}));a.href=url;a.download='WA-native-media-3460.json';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);
  console.log('Downloaded native metadata for',records.length,'cached images. No WhatsApp data changed.');
})();
