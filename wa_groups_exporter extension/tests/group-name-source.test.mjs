import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const source=fs.readFileSync(new URL('../page-bridge.js',import.meta.url),'utf8');
async function list(chats,metadata={}){
 let handler,response;
 const window={require:()=>({Chat:{models:chats},GroupMetadata:{get:id=>metadata[id]}}),addEventListener:(_,fn)=>{handler=fn},postMessage:data=>{response=data}};
 vm.runInNewContext(source,{window,location:{origin:'https://web.whatsapp.com'},document:{getElementById:()=>null}});
 await handler({source:window,origin:'https://web.whatsapp.com',data:{channel:'WA_GROUP_XLSX_V11',kind:'request',id:'list',action:'LIST'}});
 assert.equal(response.ok,true,JSON.stringify(response));return structuredClone(response);
}
test('Sync uses current group metadata subject instead of stale cached chat/contact names',async()=>{
 const out=await list([{id:'renamed@g.us',name:'Old chat title',formattedTitle:'Current subject',contact:{name:'Old contact'},groupMetadata:{subject:'Old attached metadata'}}],{'renamed@g.us':{subject:'Current subject'}});
 assert.equal(out.groups[0].id,'renamed@g.us');assert.equal(out.groups[0].name,'Current subject');
});
test('Sync name falls back to attached subject, then formatted title, then legacy name',async()=>{
 const out=await list([{id:'a@g.us',name:'Old A',groupMetadata:{subject:'Current A'}},{id:'b@g.us',name:'Old B',formattedTitle:'Current B'},{id:'c@g.us',name:'Legacy C'}]);
 assert.deepEqual(out.groups.map(g=>g.name),['Current A','Current B','Legacy C']);
});
test('Archived joined group stays present with current name and same unique ID',async()=>{
 const out=await list([{id:'5092@g.us',name:'Group 5092',archive:true,groupMetadata:{subject:'Group 5092',participants:{iAmMember:()=>true}}},{id:'contact@c.us',name:'Direct contact'}]);
 assert.deepEqual(out.groups,[{id:'5092@g.us',name:'Group 5092',archived:true}]);assert.equal(out.totalChats,2);
});
