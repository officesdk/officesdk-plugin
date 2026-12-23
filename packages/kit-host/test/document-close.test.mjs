import test from 'node:test';
import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { fileURLToPath } from 'node:url';
import { KitDocuments } from '../src/documents.mjs';

// A controllable wire, not a fake clock: every race waits for the actual request.
const path = fileURLToPath(new URL('../../../test/fixtures/sample.docx', import.meta.url));
const tick = () => new Promise(resolve => setImmediate(resolve));
const writer = { id:'writer', principal:'owner' }, reader = { id:'reader', principal:'owner' };
const edit = { seq:0, body:'edit', format:'mow-v1' };

function fixture() {
  const events = [], logs = [], responses = {};
  let dirty=false;
  const client = {
    ready: async () => ({ capabilities:['documentClose'] }),
    async request(op, fields) {
      events.push(op);
      if (op === 'close') assert.deepEqual(fields, {documentId:'doc'});
      const override = await responses[op]?.(fields);
      if (override) return override;
      if (op === 'change') dirty=true;
      if (op === 'save' || op === 'import') dirty=false;
      return {ok:true,documentId:'doc',suite:'document',content:'{}',unsaved:dirty};
    },
  };
  const kit = Object.assign(new EventEmitter(), { generation:1, client, ready:async()=>kit.client, stop:()=>events.push('stop') });
  const docs = new KitDocuments({ kit, stat:async()=>({absolutePath:path,version:'v1'}),
    writeAccess:async()=>'allowed', authorize:async()=>{}, warn:text=>logs.push(text) });
  const open = async (peer=writer) => (await docs.open({sessionId:peer.id},'doc.docx',peer)).id;
  const block = op => {
    const hit=Promise.withResolvers(), gate=Promise.withResolvers();
    responses[op]=()=>{hit.resolve();return gate.promise;};
    return { hit:hit.promise, resume:gate.resolve };
  };
  return { kit,client,docs,open,events,logs,responses,block };
}

for (const cause of ['manual','auto','clean','expire','dispose','abandon','inert']) {
  test('documentClose: '+cause+' releases exactly once after the final applicable write', async()=>{
    const {docs,open,events}=fixture();
    const v=await open();
    if (['manual','auto','inert'].includes(cause)) await docs.change(v,writer,{...edit,inert:cause==='inert'});
    if (cause==='manual') await docs.save(v,writer);
    if (cause==='expire') { docs.views.get(v).expires=0; await docs.expire(); }
    else if (cause==='dispose') await docs.dispose();
    else if (cause==='abandon') assert.deepEqual(await docs.abandon(v,writer),{closed:true,unsaved:false});
    else await Promise.all([docs.close(v,writer),docs.close(v,writer)]);
    await docs.close(v,writer);
    assert.equal(docs.views.size,0);
    assert.deepEqual(events,['open',...(['manual','auto'].includes(cause)?['change','save']:cause==='inert'?['change','import']:[]),'close',...(cause==='dispose'?['stop']:[])]);
  });
}

test('documentClose: a queued edit is saved and further changes are refused as soon as close starts',async()=>{
  const {docs,open,events,block}=fixture(), v=await open();
  const gate=block('change'), change=docs.change(v,writer,edit);
  await gate.hit;
  const closed=docs.close(v,writer);
  await assert.rejects(docs.change(v,writer,{...edit,seq:1}),{code:'lease-unavailable'});
  assert.deepEqual(events,['open','change']);
  gate.resume();
  await change;
  assert.equal((await closed).saved,true);
  assert.deepEqual(events,['open','change','save','close']);
});

test('documentClose: save authorization, write and confirmation all precede close',async()=>{
  const {docs,open,events,kit}=fixture(), v=await open();
  await docs.change(v,writer,edit);
  const allowed=Promise.withResolvers(), verified=Promise.withResolvers();
  docs.authorize=()=>allowed.promise;
  const checking=Promise.withResolvers();
  kit.verifySaved=()=>{checking.resolve();return verified.promise;};
  const saving=docs.save(v,writer), closed=docs.close(v,writer);
  await tick();
  assert.deepEqual(events,['open','change']);
  allowed.resolve();
  await checking.promise;
  assert(!events.includes('close'));
  verified.resolve();
  await Promise.all([saving,closed]);
  assert.deepEqual(events,['open','change','save','close']);
});

test('documentClose: an edit accepted during the first write needs another save',async()=>{
  const {docs,open,events,block}=fixture(), v=await open();
  await docs.change(v,writer,edit);
  const gate=block('save'), saving=docs.save(v,writer);
  await gate.hit;
  await docs.change(v,writer,{...edit,seq:1});
  const closing=docs.close(v,writer);
  gate.resume();
  await Promise.all([saving,closing]);
  assert.deepEqual(events,['open','change','save','change','save','close']);
});

for(const cause of ['write-denied','save-error','verify-error','unknown','abandon','no-autosave','inert-error','AI']) {
  test('documentClose: a final reader cannot unlock after '+cause,async()=>{
    const {docs,open,kit,events,responses}=fixture();
    const v=await open(), r=await open(reader);
    if(cause==='write-denied') docs.writeAccess=async()=>'denied';
    if(cause==='save-error') responses.save=()=>({ok:false,code:'file-changed'});
    if(cause==='verify-error') kit.verifySaved=async()=>{throw Error('invalid saved package');};
    if(cause==='inert-error') responses.import=()=>({ok:false,code:'unavailable'});
    if(cause==='unknown') responses.change=()=>({ok:false,unknown:true});
    const done=cause==='AI'?docs.aiBegin(v,writer):null;
    const change=docs.change(v,writer,{...edit,inert:cause==='inert-error'});
    if(cause==='unknown') await assert.rejects(change); else await change;
    if(cause==='abandon')assert.equal((await docs.abandon(v,writer)).unsaved,true);
    else await docs.close(v,writer,{autosave:cause!=='no-autosave'});
    await docs.close(r,reader);
    done?.(); await tick();
    assert(!events.includes('close') && !events.includes('discard'));
    if(cause==='inert-error')return;
    delete responses.save; kit.verifySaved=undefined; docs.writeAccess=async()=>'allowed';
    const recovered=await open();
    await docs.save(recovered,writer);
    await docs.close(recovered,writer);
    assert.equal(events.filter(x=>x==='close').length,1);
  });
}

test('documentClose: the same tab takes over, another Session stays read-only, concurrent closes coalesce',async()=>{
  const {docs,open,events}=fixture(),v=await open(),w=await open();
  await docs.close(v,writer);
  const r=await open(reader);
  assert(!docs.views.get(r).writer);
  await docs.close(w,reader);
  assert(docs.views.has(w));
  await Promise.all([docs.close(w,writer),docs.close(r,reader)]);
  assert.deepEqual(events,['open','open','open','close']);
});

test('documentClose: a new pending open protects the next view, and a pending close blocks a later open',async()=>{
  const {docs,open,events,block}=fixture(),v=await open();
  const opening=block('open'), second=open(reader);
  await opening.hit;
  const closeFirst=docs.close(v,writer); await tick();
  assert.deepEqual(events,['open','open']);
  opening.resume();
  const r=await second; await closeFirst;
  assert.deepEqual(events,['open','open']);
  const closing=block('close'), end=docs.close(r,reader);
  await closing.hit;
  const next=open();
  await tick();await tick();
  assert.deepEqual(events,['open','open','close']);
  closing.resume();await end;
  const id=await next;
  await docs.change(id,writer,edit);
  await docs.close(id,writer);
  assert.deepEqual(events,['open','open','close','open','change','save','close']);
});

test('documentClose: unload waits for an opening document and its release before stop',async()=>{
  const {docs,open,events,block}=fixture(), gate=block('open'), opening=open();
  await gate.hit;
  const end=docs.dispose();gate.resume();
  await Promise.all([end,opening]);
  assert.deepEqual(events,['open','close','stop']);
  await assert.rejects(open(),{code:'unavailable'});
});

for (const [fault,code] of [[{content:''},'invalid-format'],[{suite:'sheet'},'unsupported-format'],[{cacheDir:'hidden'},'unavailable']]) {
  test('documentClose: failed validation keeps '+code+' even when release fails', async()=>{
    const {open,responses,events,docs}=fixture();
    responses.open=()=>({ok:true,documentId:'doc',suite:'document',content:'{}',unsaved:false,...fault});
    responses.close=()=>{throw Error('network down');};
    await assert.rejects(open(),{code});
    assert.equal(docs.views.size,0);
    assert.deepEqual(events,['open','close']);
    responses.open=()=>({ok:true,documentId:'doc',suite:'document',content:'',unsaved:true});
    await assert.rejects(open(),{code:'invalid-format'});
    assert.deepEqual(events,['open','close','open']);
  });
}

test('documentClose: capability, live generation and connection are checked after ready',async()=>{
  for(const change of ['legacy','down','generation','client']) {
    const {open,docs,client,kit,events}=fixture(), v=await open();
    if (change==='down')kit.emit('down',{generation:1});
    client.ready=async()=>{
      if(change==='generation')kit.generation++;
      if(change==='client')kit.client={};
      return change==='legacy'?{ready:true}:{capabilities:['documentClose']};
    };
    await docs.close(v,writer);
    assert.deepEqual(events,['open']);
  }
});

test('documentClose: a reused ID in another generation never inherits the old writer, dirtiness or release',async()=>{
  const {docs,open,client,kit,events}=fixture();
  const v=await open();await docs.change(v,writer,edit);
  kit.emit('down',{generation:1});kit.generation++;
  kit.client={...client,request:async op=>{events.push('new-'+op);return {ok:true,documentId:'doc',suite:'document',content:'{}',unsaved:false};}};
  const fresh=await open();
  await docs.close(v,writer);await docs.close(fresh,writer);
  assert.deepEqual(events,['open','change','new-open','new-close']);
});

test('documentClose: explicit refusal, unknown and already closed never cause a retry or a discard', async()=>{
  for(const code of ['document-not-open','op-forbidden','document-unsaved','unknown']){
    const {docs,open,events,responses,logs}=fixture(),v=await open();
    responses.close=()=>({ok:false,...(code==='unknown'?{unknown:true}:{code})});
    await docs.close(v,writer);await docs.close(v,writer);
    assert.deepEqual(events,['open','close']);
    assert.equal(logs.length,code==='document-not-open'?0:1);
  }
});

test('documentClose: same-tab reload takes its snapshot after pending changes and restores the old lease on failure',async()=>{
  const {docs,open,events,block,responses}=fixture(),id=await open();
  const gate=block('change'), changing=docs.change(id,writer,edit);
  await gate.hit;
  const reload=open();
  for(let i=0;i<100 && !docs.views.get(id)?.replacing;i++) await tick();
  assert(docs.views.get(id)?.replacing);
  assert.deepEqual(events,['open','change']);
  gate.resume();await changing;
  const next=await reload;
  assert(docs.view(next,writer).unsaved);
  responses.open=()=>({ok:false,code:'path-missing'});
  await assert.rejects(open(),{code:'not-found'});
  assert(docs.view(next,writer).writer);
  await docs.close(next,writer);
  assert.deepEqual(events,['open','change','open','open','save','close']);
});

test('documentClose: deferred finalization waits for a clean AI operation or a table transaction',async()=>{
  for (const kind of ['AI','table']){
    const {docs,open,events}=fixture(), id=await open();
    const gate=Promise.withResolvers();
    const finish=kind==='AI'?docs.aiBegin(id,writer):gate.resolve;
    const work=kind==='table'?docs.commitTable(id,writer,()=>gate.promise):null;
    const closing=docs.close(id,writer);
    await tick();
    assert.deepEqual(events,['open']);
    finish();await Promise.all([work,closing]);await tick();
    assert.deepEqual(events,['open','close']);
  }
});

test('documentClose: a thrown change, a missing dirty flag or a failed verification cannot trigger an unlock',async()=>{
  for (const kind of ['throw','no-flag','verification']){
    const {docs,open,events,responses,kit}=fixture();
    if(kind==='no-flag')responses.open=()=>({ok:true,documentId:'doc',suite:'document',content:'{}'});
    const id=await open();
    if(kind==='throw'){
      responses.change=()=>{throw Error('lost connection');};
      await assert.rejects(docs.change(id,writer,edit));
    }
    if(kind==='verification'){
      await docs.change(id,writer,edit);
      kit.verifySaved=async()=>{throw Error('bad archive');};
      await assert.rejects(docs.save(id,writer));
    }
    await docs.close(id,writer);
    assert(!events.includes('close'));
    assert.equal(events.filter(x=>x==='save').length,kind==='verification'?1:0);
  }
});

test('documentClose: a media upload must finish before the view is released',async()=>{
  const {docs,open,events,client,block}=fixture(),id=await open();
  const gate=block('finish-media-write');
  client.side={writeBody:async()=>{}};
  const writing=docs.writeMedia(id,writer,{extension:'png',kind:'image',bytes:Buffer.from('a')});
  await gate.hit;
  const closing=docs.close(id,writer);
  await tick();assert(!events.includes('close'));
  gate.resume({ok:true,reference:'new.png'});
  await Promise.all([writing,closing]);
  assert.deepEqual(events,['open','begin-media-write','finish-media-write','close']);
});

test('documentClose: a failed in-flight save is not retried automatically by close',async()=>{
  const {docs,open,events,block}=fixture(),id=await open();
  await docs.change(id,writer,edit);
  const gate=block('save'), saving=docs.save(id,writer);
  await gate.hit;
  const closing=docs.close(id,writer);
  gate.resume({ok:false,code:'file-changed'});
  await assert.rejects(saving,{code:'source-changed'});
  assert.equal((await closing).saved,false);
  assert.deepEqual(events,['open','change','save']);
});
