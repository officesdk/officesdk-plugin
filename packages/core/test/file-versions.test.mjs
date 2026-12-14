import test from 'node:test';
import assert from 'node:assert/strict';
import {mkdtemp,readFile,writeFile,rm,readdir} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {FileVersions} from '../src/file-versions.mjs';
import {zip} from '../src/zip.mjs';
import {realpathSync} from 'node:fs';

for(const [ext,part] of Object.entries({docx:'word/document.xml',xlsx:'xl/workbook.xml',pptx:'ppt/presentation.xml'})){
  test('checkpoint and recover '+ext+' to a verified, distinct sibling, scoped to owner and workspace',async t=>{
    const root=realpathSync(await mkdtemp(join(tmpdir(),'versions-')));
    t.after(()=>rm(root,{force:true,recursive:true}));
    const file=join(root,'采购.'+ext),dir=join(root,'private');
    const first=await readFile(new URL('../../../test/fixtures/sample.'+ext,import.meta.url));
    const store=new FileVersions(dir,{withFileLock:(_,op)=>op(),writeFileAtomic:writeFile});
    const run=(action,extra={})=>store.run({principal:'owner',workspaceRoot:root,file,action,check:async()=>{},...extra});
    await writeFile(file,first);
    const {versions:[id]}=await run('checkpoint');
    assert.deepEqual((await run('checkpoint')).versions,[id]);
    assert.deepEqual((await run('versions',{workspaceRoot:'elsewhere'})).versions,[]);
    await assert.rejects(run('versions',{principal:'guest'}),{code:'forbidden'});
    await assert.rejects(run('restore:../wrong'),{code:'not-found'});
    const second=zip({'[Content_Types].xml':'types',[part]:'second'});
    await writeFile(file,second);
    await assert.rejects(run('restore:'+id,{check:async path=>{if(path)throw Error('denied');}}),/denied/);
    const {path}=await run('restore:'+id);
    assert.deepEqual(await readFile(path),first);
    assert.deepEqual(await readFile(file),second);
    const folder=(await readdir(dir))[0];
    await writeFile(join(dir,folder,id),second);
    await assert.rejects(run('restore:'+id),{code:'invalid-output'});
    for(let i=0;i<6;i++){
      await writeFile(file,zip({'[Content_Types].xml':'types',[part]:String(i)}));
      await run('checkpoint');
    }
    assert.equal((await run('versions')).versions.length,5);
  });
}
