import {existsSync,readdirSync} from 'node:fs';
import os from 'node:os';
import path from 'node:path';

// Prefer the client's own CLI. Windows GUI processes often have no CLI on PATH.
export function resourceRoots(app, platform = process.platform, env = process.env, home = os.homedir(), list = readdirSync) {
  if (platform === 'darwin') {
    return ['/Applications', path.join(home,'Applications')].map(dir =>
      path.join(dir, app + '.app', 'Contents', 'Resources'));
  }
  if (platform !== 'win32') return [];
  const win = path.win32;
  const local = env.LOCALAPPDATA || win.join(home, 'AppData', 'Local');
  const roots = [win.join(local,'Programs'), local, env.ProgramW6432, env.ProgramFiles, env['ProgramFiles(x86)']];
  const override = env['OFFICESDK_' + app.toUpperCase().replaceAll(' ','_') + '_RESOURCES'];
  const dirs = [override, app === 'WorkBuddy' && env.WORKBUDDY_RESOURCES_PATH];
  for (const root of roots.filter(Boolean)) {
    const install=win.join(root,app);
    dirs.push(win.join(install,'resources'));
    if(app==='WorkBuddy'){
      // The Windows launcher keeps each client release under versions/<semver>.
      const versions=win.join(install,'versions');
      let releases=[];
      try {releases=list(versions);} catch(error){if(!['ENOENT','ENOTDIR','EACCES','EPERM'].includes(error.code))throw error;}
      for(const version of releases.filter(v=>/^\d+\.\d+\.\d+(?:\.\d+)?$/.test(v))
        .sort((a,b)=>b.localeCompare(a,'en',{numeric:true})))dirs.push(win.join(versions,version,'resources'));
    }
    if (app.includes(' ')) dirs.push(win.join(root, app.replaceAll(' ',''), 'resources'));
  }
  return [...new Set(dirs.filter(dir => dir && win.isAbsolute(dir)))];
}

export function resourceFile(app, ...relative) {
  for (const dir of resourceRoots(app)) {
    for (const file of relative) {
      const candidate = path.join(dir,file);
      if (existsSync(candidate)) return candidate;
    }
  }
}

// Do not pass paths supplied by users through cmd.exe or concatenate shell arguments.
export function desktopCli(app, command, relative) {
  const windows = process.platform === 'win32';
  const name = windows ? command + '.exe' : command;
  const executable = resourceFile(app, windows ? relative + '.exe' : relative);
  if (executable) return executable;
  if (windows && command === 'codex') {
    for (const dir of (process.env.PATH || '').split(';').filter(path.isAbsolute)) {
      const script = path.join(dir, 'node_modules/@openai/codex/bin/codex.js');
      if (existsSync(script)) return script;
    }
  }
  return name;
}

export function nodePackageManager() {
  if (process.platform !== 'win32') return ['npm'];
  const cli = path.join(path.dirname(process.execPath), 'node_modules/npm/bin/npm-cli.js');
  if (existsSync(cli)) return [process.execPath, cli];
  const npm = process.env.npm_execpath;
  if (npm && path.isAbsolute(npm) && path.basename(npm) === 'npm-cli.js' && existsSync(npm)) {
    return [process.execPath, npm];
  }
  throw Error('Install Node.js with npm before installing OfficeSDK.');
}

// Launch the packaged Electron CLI directly for local archives and paths with spaces.
// Keep cmd.exe as a fallback only for plain npm specs accepted by the DSH launcher.
export function dshCommand(args, {platform=process.platform, env=process.env, exists=existsSync}={}) {
  if(platform!=='win32')return {file:env.DSH_CLI || desktopCli('DeepSeek Harness','dsh','runtime/cli/bin/dsh'),args};
  const win=path.win32;
  const roots=resourceRoots('DeepSeek Harness',platform,env,env.USERPROFILE || os.homedir());
  const paths=(env.PATH||env.Path||'').split(';').filter(dir=>win.isAbsolute(dir));
  let cmd;
  if(env.DSH_CLI && win.isAbsolute(env.DSH_CLI) && exists(env.DSH_CLI)){
    if(/\.exe$/i.test(env.DSH_CLI))return {file:env.DSH_CLI,args};
    if(/\.(cmd|bat)$/i.test(env.DSH_CLI))cmd=env.DSH_CLI;
  }
  for(const location of [cmd && win.dirname(cmd),...paths].filter(Boolean)){
    if(/\\runtime\\cli\\bin$/i.test(location))roots.push(win.resolve(location,'../../..'));
  }
  for(const r of roots){
    const bin=win.join(r,'runtime/cli/bin');
    const exe=win.join(bin,'dsh.exe');
    if(exists(exe))return {file:exe,args};
    for(const app of ['DeepSeek Harness.exe','DeepSeekHarness.exe','DSH.exe']){
      const launcher=win.join(r,'..',app);
      if(exists(launcher) && exists(win.join(r,'app.asar'))){
        return {file:launcher,args:['--expose-internals',win.join(r,'app.asar/dsh/node_modules/@deepseek-ai/dsh-desktop-host/lib/cli.js'),...args],env:{ELECTRON_RUN_AS_NODE:'1'}};
      }
    }
    if(!cmd && exists(win.join(bin,'dsh.cmd')))cmd=win.join(bin,'dsh.cmd');
  }
  for(const dir of paths){
    if(exists(win.join(dir,'dsh.exe')))return {file:win.join(dir,'dsh.exe'),args};
    if(!cmd && exists(win.join(dir,'dsh.cmd')))cmd=win.join(dir,'dsh.cmd');
  }
  if(!cmd)throw Error('DeepSeek Harness CLI not found. Set DSH_CLI or OFFICESDK_DEEPSEEK_HARNESS_RESOURCES.');
  if(/["%!^\r\n]/.test(cmd) || !args.every(a=>/^[A-Za-z0-9_@.\/:+-]+$/.test(a)))
    throw Error('Cannot safely pass this path to dsh.cmd. Set OFFICESDK_DEEPSEEK_HARNESS_RESOURCES to the desktop resources folder.');
  return {file:env.ComSpec || 'cmd.exe',args:['/d','/s','/c','""'+cmd+'" '+args.join(' ')+'"'],windowsVerbatimArguments:true};
}
