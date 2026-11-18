import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
const source=fs.readFileSync(new URL('../content.js',import.meta.url),'utf8');
const KEY='wa_group_xlsx_v11';
const initial={groups:[{id:'a@g.us',name:'Old name',archived:true,custom:{value:7}},{id:'b@g.us',name:'Deleted'},{id:'c@g.us',name:'Unselected'}],selectedIds:['a@g.us','b@g.us'],profiles:{'Old name':{phone:'+923001234567',formatted:'Alice'}},from:'2026-11-01',to:'2026-11-13',types:{image:true},photoReview:null};
async function sync(saved,live,error=false,script=source){
 let listener,pageListener,writes=0;
 const storage=structuredClone(saved);
 const window={addEventListener:(_,fn)=>{pageListener=fn},postMessage:request=>queueMicrotask(()=>pageListener({source:window,origin:'https://web.whatsapp.com',data:{channel:request.channel,kind:'response',id:request.id,ok:!error,error:error?'Read failed':undefined,groups:live,totalChats:20}}))};
 const context={window,location:{origin:'https://web.whatsapp.com'},console,setTimeout:()=>1,clearTimeout:()=>{},setInterval:()=>1,chrome:{runtime:{onMessage:{addListener:fn=>{listener=fn}}},storage:{local:{get:async()=>({[KEY]:structuredClone(storage)}),set:async values=>{Object.assign(storage,values[KEY]);writes++}}}}};
 vm.runInNewContext(script,context);
 const reply=await new Promise(resolve=>listener({type:'SYNC_GROUPS'},{},resolve));
 return {state:structuredClone(storage),reply:structuredClone(reply),writes};
}
test('nonempty sync reconciles IDs, renames only name, prunes deleted selection and adds new groups',async()=>{
 const out=await sync(initial,[{id:'a@g.us',name:'New name',archived:false},{id:'c@g.us',name:'Unselected renamed'},{id:'d@g.us',name:'New group'}]);
 assert(!out.reply.error);
 assert.deepEqual(out.state.groups.find(g=>g.id==='a@g.us'),{...initial.groups[0],name:'New name'});
 assert.deepEqual(out.state.selectedIds,['a@g.us']);
 assert.deepEqual(out.state.groups.map(g=>g.id).sort(),['a@g.us','c@g.us','d@g.us']);
 assert.deepEqual(out.state.profiles['New name'],initial.profiles['Old name']);
 for(const k of ['from','to','types','photoReview'])assert.deepEqual(out.state[k],initial[k]);
});
test('zero groups or failed scan leaves saved groups and selected IDs byte-for-byte unchanged',async()=>{
 for(const [live,error] of [[[],false],[undefined,true],[undefined,false]]){
  const out=await sync(initial,live,error);
  assert.deepEqual(out.state,initial);assert.equal(out.writes,0);
 }
});
test('groups with equal names remain distinct IDs and preserve selected state',async()=>{
 const out=await sync(initial,[{id:'a@g.us',name:'Same'},{id:'c@g.us',name:'Same'}]);
 assert.equal(out.state.groups.length,2);assert.deepEqual(out.state.selectedIds,['a@g.us']);
});
test('renaming never overwrites an existing destination profile and repeated sync is stable',async()=>{
 const saved={...initial,profiles:{...initial.profiles,'New name':{phone:'existing'}}};
 const live=[{id:'a@g.us',name:'New name'},{id:'c@g.us',name:'Unselected'}];
 const first=await sync(saved,live),second=await sync(first.state,live);
 assert.deepEqual(first.state.profiles['New name'],saved.profiles['New name']);
 assert.deepEqual(second.state.groups,first.state.groups);assert.deepEqual(second.state.selectedIds,first.state.selectedIds);
});
test('sync label and status omit only requested text',()=>{
 const html=fs.readFileSync(new URL('../popup.html',import.meta.url),'utf8');
 const popup=fs.readFileSync(new URL('../popup.js',import.meta.url),'utf8');
 assert.match(html,/>Sync groups<\/button>/);assert(!html.includes('>Scan groups<'));
 assert(!popup.includes('No scrolling used.'));
 assert(popup.includes('groups discovered (${data.totalChats} chat records). ${selected.size} selected.'));
});
