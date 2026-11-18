import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const root=new URL('../',import.meta.url);
async function download(options={}){
 const listeners=[];let file,replyResolve,queriedTab,writes=0;
 const report=options.report??{records:[{id:'5092@g.us',name:'نعمان — گروپ'}],groupRecords:1};
 const context=vm.createContext({console,Blob,TextEncoder,Uint8Array,btoa,chrome:{
  runtime:{onMessage:{addListener:fn=>listeners.push(fn)}},
  tabs:{query:async()=>options.tabs??[{id:1,active:false},{id:2,active:true}],sendMessage:async(id,msg)=>{
   queriedTab=id;assert.equal(msg.type,'GROUP_DIAGNOSTIC');
   if(options.disconnected)throw Error('Receiving end does not exist');
   return options.response??{ok:true,report};
  }},
  storage:{local:{get:async()=>{writes++;throw Error('Diagnostic must not read saved state');},set:async()=>{writes++;throw Error('Diagnostic must not write saved state');}}},
  downloads:{download:async args=>{if(options.rejected)throw Error('Download blocked');file=args;return 42;}}
 },importScripts:(...names)=>names.forEach(name=>vm.runInContext(fs.readFileSync(new URL(name,root),'utf8'),context))});
 vm.runInContext(fs.readFileSync(new URL('background.js',root),'utf8'),context);
 const reply=new Promise(resolve=>{replyResolve=resolve});
 const accepted=listeners.map(fn=>fn({type:'DOWNLOAD_GROUP_DIAGNOSTIC'},{},replyResolve)).some(v=>v===true);
 return {reply:accepted?await reply:null,file,queriedTab,writes};
}
test('Background owns diagnostic collection and confirmed download initiation independently of popup Blob URLs',async()=>{
 const out=await download();assert.equal(out.reply?.ok,true,JSON.stringify(out.reply));
 assert.equal(out.reply.id,42);assert.equal(out.queriedTab,2);assert.equal(out.writes,0);
 assert.equal(out.file.filename,'WA-group-sync-diagnostic.json');
 const decoded=JSON.parse(Buffer.from(out.file.url.split(',')[1],'base64').toString('utf8'));
 assert.equal(decoded.records[0].name,'نعمان — گروپ');assert.equal(out.file.saveAs,false);
});
test('Missing WhatsApp, disconnected tab and download rejection surface errors without false success',async()=>{
 for(const opts of [{tabs:[]},{disconnected:true},{rejected:true},{response:{error:'Reload extension and refresh WhatsApp Web'}},{response:{ok:true,report:{}}}]){
  const out=await download(opts);assert(out.reply?.error,JSON.stringify(out));assert.equal(out.file,undefined);assert.equal(out.writes,0);
 }
});
