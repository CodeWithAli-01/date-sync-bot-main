import test from 'node:test';
import assert from 'node:assert/strict';
import vm from 'node:vm';
import fs from 'node:fs';
const context={};vm.runInNewContext(fs.readFileSync(new URL('../media-identity.js',import.meta.url),'utf8'),context);
const inspect=context.WAMediaIdentity.inspect;
test('explicit protocol HD child markers, not dimensions, identify replacement candidates',()=>{
 assert.equal(inspect({contextInfo:{pairedMediaType:4}}).kind,'hd-image-child');
 assert.equal(inspect({messageContextInfo:{messageAssociation:{associationType:10,parentMessageKey:{id:'parent'}}}}).kind,'hd-image-child');
});
test('ordinary HD, INIT, time and hash do not establish child identity',()=>{
 for(const r of [{width:2160,height:3840,mediaData:{mediaStage:'INIT'}},{t:100},{filehash:'same'},{parentMsgId:'carousel-parent'},{associatedChildMessage:{}}])assert.equal(inspect(r).kind,'unknown');
});
test('SD parents, album children and contradictory signals are retained as separate classes',()=>{
 assert.equal(inspect({pairedMediaType:3}).kind,'sd-image-parent');
 assert.equal(inspect({messageAssociation:{associationType:1,parentMessageKey:{id:'album'}}}).kind,'album-image');
 assert.equal(inspect({pairedMediaType:4,messageAssociation:{associationType:1}}).kind,'conflicting');
});
test('missing HD parent key and other association types are inconclusive',()=>{
 assert.equal(inspect({messageAssociation:{associationType:10}}).kind,'unknown');
 assert.equal(inspect({messageAssociation:{associationType:7,parentMessageKey:{id:'p'}}}).kind,'unknown');
});
