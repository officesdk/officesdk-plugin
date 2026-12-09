import assert from 'node:assert/strict';
import test from 'node:test';
import path from 'node:path';
import { mkdtemp, rm, mkdir, writeFile, readdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { checkChatInstall, matchesWorkBuddyTransport, windowsInstallCommand } from '../bin/workbuddy.mjs';
import { chooseHost } from '../bin/hosts.mjs';
import { resourceRoots, dshCommand } from '../bin/desktop.mjs';

const home = 'C:\\Users\\测试 User';
const local = path.win32.join(home,'AppData','Local');
const env = { USERPROFILE:home, LOCALAPPDATA:local };
const app = path.win32.join(local,'Programs','DeepSeek Harness');
const resources = path.win32.join(app,'resources');

test('Windows identifies both clients by executable and keeps the nearest parent', () => {
  const dsh = app+'\\DeepSeek Harness.exe';
  const wb = 'D:\\Tools\\WorkBuddy\\versions\\5.12.3\\WorkBuddy-app.exe';
  assert.equal(chooseHost(null,{},['node.exe',dsh,wb]),'dsh');
  assert.equal(chooseHost(null,{},['powershell.exe',wb,dsh]),'workbuddy');
  assert.equal(chooseHost(null,{CODEBUDDY_CONFIG_DIR:home+'\\.workbuddy'},[]),'workbuddy');
  assert.throws(()=>chooseHost(null,{},['NotWorkBuddy.exe']),/Select/);
});

test('WorkBuddy finds versioned resources in numeric order and ignores non-version folders', () => {
  const root=local+'\\Programs\\WorkBuddy\\versions';
  const dirs=resourceRoots('WorkBuddy','win32',env,home,dir=>dir===root?['5.9.0','5.12.3','cache','..','5.11.10']:[]);
  assert.deepEqual(dirs.filter(dir=>dir.startsWith(root)),['5.12.3','5.11.10','5.9.0'].map(v=>path.win32.join(root,v,'resources')));
  assert.equal(resourceRoots('WorkBuddy','win32',{...env,WORKBUDDY_RESOURCES_PATH:'D:\\WB\\resources'},home,()=>[])[0],'D:\\WB\\resources');
});

test('DSH uses the desktop CLI without interpreting an archive path as shell syntax', () => {
  const exe=app+'\\DeepSeek Harness.exe';
  const files=new Set([exe,resources+'\\app.asar']);
  const args=['plugin','--profile','desktop','add',home+'\\开发 & 测试\\office.tgz'];
  const cmd=dshCommand(args,{platform:'win32',env,exists:file=>files.has(file)});
  assert.equal(cmd.file,exe);
  assert.deepEqual(cmd.args.slice(2),args);
  assert.equal(cmd.env.ELECTRON_RUN_AS_NODE,'1');
  assert.equal(cmd.args[1],resources+'\\app.asar\\dsh\\node_modules\\@deepseek-ai\\dsh-desktop-host\\lib\\cli.js');
});

test('DSH .cmd fallback accepts registry coordinates only, with no command injection', () => {
  const cli='D:\\DeepSeek Harness\\bin\\dsh.cmd';
  const options={platform:'win32',env:{...env,DSH_CLI:cli},exists:file=>file===cli};
  const add=['plugin','--profile','desktop','add'];
  const cmd=dshCommand([...add,'@officesdk/officesdk-plugin-dsh@1.0.6'],options);
  assert.equal(cmd.windowsVerbatimArguments,true);
  assert.equal(cmd.args.at(-1),'""'+cli+'" plugin --profile desktop add @officesdk/officesdk-plugin-dsh@1.0.6"');
  for(const arg of [home+'\\office.tgz','x&y','%VAR%','y|x','x\nz']) {
    assert.throws(()=>dshCommand([...add,arg],options),/safely/);
  }
});

test('WorkBuddy checks the installed Windows tool entry, not only the version and enabled flag', () => {
  const target=path.win32.join(home,'.officesdk','workbuddy','marketplace');
  const entry={type:'stdio',command:'C:\\Program Files\\nodejs\\node.exe',args:[path.win32.join(target,'plugins','officesdk','src','mcp.mjs')]};
  const matches=installed=>matchesWorkBuddyTransport(installed,entry,target,'win32');
  assert.equal(matches({...entry}),true);
  assert.equal(matches({...entry,command:'node'}),false);
  assert.equal(matches({...entry,args:['other.mjs']}),false);
  assert.equal(matches({...entry,args:[...entry.args,'extra']}),false);
  assert.equal(matches(undefined),false);
  const http={type:'http',url:'http://127.0.0.1:4242/mcp'};
  assert.equal(matchesWorkBuddyTransport(http,http,target,'win32'),false);
  assert.equal(matchesWorkBuddyTransport(http,http,target,'darwin'),true);
  assert.equal(matchesWorkBuddyTransport({...http,url:undefined},http,target,'darwin'),false);
});

test('a restricted WorkBuddy chat cannot claim a new install or accept a stale source', async t => {
  const profile=await mkdtemp(path.join(tmpdir(),'office-wb-'));
  const saved={...process.env};
  t.after(async()=>{
    for(const key of ['WORKBUDDY_CONFIG_DIR','CODEBUDDY_DISABLE_PLUGIN_INSTALLS']){
      if(saved[key]===undefined)delete process.env[key];else process.env[key]=saved[key];
    }
    await rm(profile,{recursive:true,force:true});
  });
  process.env.WORKBUDDY_CONFIG_DIR=profile;
  process.env.CODEBUDDY_DISABLE_PLUGIN_INSTALLS='1';
  const target=path.join(profile,'empty target');
  const version='1.0.6-test.3';
  await assert.rejects(checkChatInstall(target,version,true),err=>
    /本次未安装/.test(err.message)&&!err.message.includes('@officesdk/'));
  assert.deepEqual(await readdir(profile),[]);
  const json=(file,obj)=>writeFile(path.join(profile,file),JSON.stringify(obj));
  await mkdir(path.join(profile,'plugins'));
  await json('settings.json',{enabledPlugins:{'officesdk@officesdk':true}});
  await json('plugins/installed_plugins.json',{plugins:{'officesdk@officesdk':[{scope:'user',version,installPath:target}]}});
  await json('plugins/known_marketplaces.json',{officesdk:{installLocation:'other'}});
  await assert.rejects(checkChatInstall(target,version),/本次未安装/);
  process.env.CODEBUDDY_DISABLE_PLUGIN_INSTALLS='0';
  assert.equal(await checkChatInstall(target,version),false);
});

test('Windows PowerShell fallback uses the actual Node folder, literal paths and pinned package', () => {
  const node=String.raw`C:\测试 User's & Co\node.exe`;
  const cmd=windowsInstallCommand(node,'1.0.6');
  assert.ok(cmd.includes(String.raw`$nodeDir='C:\测试 User''s & Co'`));
  assert.ok(cmd.includes(String.raw`& "$nodeDir\npx.cmd" --yes @officesdk/officesdk-plugin@1.0.6 --host workbuddy`));
  assert.equal(cmd.split('测试 User').length,2);
  assert.ok(cmd.includes("$env:Path=$nodeDir+';'+$oldPath"));
  assert.ok(cmd.includes('finally { $env:Path=$oldPath }'));
  assert.doesNotMatch(cmd,/DISABLE_PLUGIN_INSTALLS|Set-ExecutionPolicy|latest/);
  const local=windowsInstallCommand(node,'1.0.6-test.5',home);
  assert.ok(local.includes("$assets='"+home+"'"));
  assert.ok(local.includes(String.raw`--package="$assets\officesdk-officesdk-plugin-1.0.6-test.5.tgz" officesdk-plugin --asset-dir $assets`));
  assert.equal(local.split(home).length,2);
  assert.equal(windowsInstallCommand(node,'1.0.6','relative'),undefined);
  assert.equal(windowsInstallCommand(node,'1.0.6',home+'\nnext'),undefined);
  assert.doesNotMatch(local,/@officesdk/);
  assert.equal(windowsInstallCommand(node,'1.0.6;whoami'),undefined);
  assert.equal(windowsInstallCommand('node.exe','1.0.6'),undefined);
});
