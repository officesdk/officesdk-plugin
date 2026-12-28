/** Build the optional standalone QA Skill for a dark profile without integrated QA. The shipping assembly never invokes this. */
import {mkdtemp,mkdir,readFile,copyFile,rm,access} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,dirname,resolve} from 'node:path';
import {fileURLToPath} from 'node:url';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {constants} from 'node:fs';
const repo=fileURLToPath(new URL('../../',import.meta.url));
const out=resolve(process.argv[2]??'build/office-qa-dsh');
await mkdir(out,{recursive:true,mode:0o700});
const common=['package.json','index.mjs','plugin.yml','locale/zh.json','locale/en.json'];
const input={
  'office-qa-dsh':[...common,'audit.mjs','runner.mjs','delivery.mjs','generation.mjs','register.mjs','focus.mjs','report.mjs','skills/office-qa/SKILL.md']
};
const scratch=await mkdtemp(join(tmpdir(),'office-qa-dsh-build-'));
try {
  for (const [pkg,files] of Object.entries(input)) {
    const cwd=join(scratch,pkg);
    async function add(file,from='packages/'+pkg+'/'+file) {
      await mkdir(dirname(join(cwd,file)),{recursive:true});
      await copyFile(join(repo,from),join(cwd,file),constants.COPYFILE_EXCL);
    }
    for(const f of files) {
      if(pkg==='office-qa-dsh' && f!=='index.mjs' && f.endsWith('.mjs')) await add(f,'packages/dsh-adapter/src/qa/'+f);
      else await add(f);
    }
    await add('LICENSE','LICENSE');
    await add('icon.svg','packages/dsh-adapter/icon.svg');
    if (pkg==='office-qa-dsh') {
      for(const f of ['office_qa.py','layout.py','standalone_render.py','sheet.py','slides.py','package_check.py','requirements.txt'])
        await add('scripts/'+f,'packages/office-qa/scripts/'+f);
    }
    const [manifest]=JSON.parse(execFileSync('npm',['pack','--ignore-scripts','--offline','--json','--pack-destination',scratch],{cwd,encoding:'utf8'}));
    const tarball=join(scratch,manifest.filename);
    await access(tarball);
    const sha256=createHash('sha256').update(await readFile(tarball)).digest('hex');
    const target=join(out,manifest.filename.slice(0,-4)+'-'+sha256.slice(0,12)+'.tgz');
    await copyFile(tarball,target,constants.COPYFILE_EXCL);
    console.log(JSON.stringify({name:manifest.name,version:manifest.version,target,sha256,files:manifest.files.length}));
  }
} finally { await rm(scratch,{recursive:true,force:true}); }
