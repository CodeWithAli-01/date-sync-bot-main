import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const root=new URL('../',import.meta.url);
async function diagnostic({missingStore=false,missingHelper=false,throwingGetter=false}={}){
 const listeners=[];let handler,writes=0;
 const groups=[{id:'5092@g.us',name:'Old cached name',formattedTitle:'Display name',archive:true,
   groupMetadata:{id:'5092@g.us',subject:'Current subject',participants:{models:[{id:'PRIVATE_PARTICIPANT'}],iAmMember:()=>false}}},
   {id:'announcement@g.us',name:'Announcement',isReadOnly:true,groupMetadata:{subject:'Announcement',participants:{models:[],iAmMember:()=>true}}},
   {id:'empty@g.us',name:'Metadata unavailable'}, {id:'direct@c.us',name:'Direct contact'}];
 for(const group of groups)Object.defineProperty(group,'msgs',{get(){throw Error('Messages must not be read');}});
 const getters=throwingGetter?Object.defineProperty({},'getShouldAppearInList',{get(){throw Error('Unavailable getter')}}):{getShouldAppearInList:()=>false};
 const window={require:name=>name==='WAWebCollections'&&!missingStore?{Chat:{models:groups}}:name==='WAWebGetters'?getters:undefined,
  addEventListener:(_,fn)=>listeners.push(fn),postMessage:data=>queueMicrotask(()=>listeners.forEach(fn=>fn({source:window,origin:'https://web.whatsapp.com',data})))};
 const shared={window,location:{origin:'https://web.whatsapp.com'},console,document:{getElementById:()=>null},setTimeout:()=>1,clearTimeout:()=>{},setInterval:()=>1};
 const main=vm.createContext(shared);
 if(!missingHelper)vm.runInContext(fs.readFileSync(new URL('group-diagnostic.js',root),'utf8'),main);
 vm.runInContext(fs.readFileSync(new URL('page-bridge.js',root),'utf8'),main);
 const isolated=vm.createContext({...shared,chrome:{runtime:{onMessage:{addListener:fn=>{handler=fn}}},storage:{local:{get:async()=>{writes++;throw Error('Diagnostic must not access saved state');},set:async()=>{writes++;throw Error('Diagnostic must not write saved state');}}}}});
 vm.runInContext(fs.readFileSync(new URL('content.js',root),'utf8'),isolated);
 const response=await new Promise(resolve=>handler({type:'GROUP_DIAGNOSTIC'},{},resolve));
 return {response:structuredClone(response),writes};
}
test('Popup diagnostic command reads native metadata and actual LIST without reading messages or saved state',async()=>{
 const {response,writes}=await diagnostic();
 assert.equal(response.ok,true,JSON.stringify(response));assert.equal(writes,0);
 const report=response.report;assert.equal(report.totalChats,4);assert.equal(report.groupRecords,3);
 const row=report.records.find(r=>r.id==='5092@g.us');
 assert.equal(row.name,'Old cached name');assert.equal(row.metadata.subject,'Current subject');
 assert.equal(row.flags.archive,true);assert.equal(row.metadata.iAmMember,false);
 assert.equal(report.bridgeResponses[0].groups.find(r=>r.id==='5092@g.us').name,'Current subject');
 assert.equal(report.records.find(r=>r.id==='announcement@g.us').metadata.iAmMember,true);
 assert.equal(report.records.find(r=>r.id==='empty@g.us').metadata.subject,null);
 assert(!JSON.stringify(report).includes('PRIVATE_PARTICIPANT'));
});
test('Diagnostic unavailable states return actionable error without saved-state access',async()=>{
 for(const opts of [{missingStore:true},{missingHelper:true}]){
  const {response,writes}=await diagnostic(opts);assert(response.error);assert.equal(writes,0);
 }
});
test('Native module getter exceptions remain diagnostic unknowns, never deletion decisions',async()=>{
 const {response}=await diagnostic({throwingGetter:true});
 assert.equal(response.ok,true);assert.equal(response.report.groupRecords,3);
 assert.equal(response.report.getterSources[0].getShouldAppearInList,null);
 assert.equal(response.report.records[0].listVisibility[0].error,'Unavailable getter');
});
test('Diagnostic helper loads before bridge and explicit popup control exists',()=>{
 const manifest=JSON.parse(fs.readFileSync(new URL('manifest.json',root),'utf8'));
 const main=manifest.content_scripts.find(c=>c.world==='MAIN').js;
 assert(main.indexOf('group-diagnostic.js')<main.indexOf('page-bridge.js'));
 assert.match(fs.readFileSync(new URL('popup.html',root),'utf8'),/id="syncdiagnostic"[^>]*>Download sync diagnostic/);
});
