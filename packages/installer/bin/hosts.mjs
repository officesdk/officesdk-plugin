import path from 'node:path';
import { execFileSync } from 'node:child_process';

const clients = {
  dsh: ['DeepSeek Harness', 'DeepSeekHarness', 'dsh'],
  workbuddy: ['WorkBuddy','WorkBuddy-app'],
  codex: ['Codex'],
  antigravity: ['Antigravity', 'agy'],
  grok: ['Grok Build', 'grok-build'],
  hermes: ['Hermes Agent', 'hermes'],
  minimax: ['MiniMax Code', 'minimax-code'],
  zcode: ['ZCode'],
  cursor: ['Cursor', 'cursor-agent'],
  kimi: ['Kimi', 'Kimi Work', 'kimi-daimon'],
  qwen: ['QwenWorkCN', 'Qwen Work', '千问办公'],
  doubao: ['DoubaoWork', 'Doubao Work', '豆包工作']
};

export const hosts = Object.keys(clients);

function clientId(value) {
  if (!value) return undefined;
  const name = value.trim().toLowerCase();
  return hosts.find(id => id === name || clients[id].some(alias => alias.toLowerCase() === name));
}

export function chooseHost(explicit, env, parents) {
  const specified = explicit || env.OFFICESDK_HOST;
  if (specified) {
    const found = clientId(specified);
    if (!found) throw Error('Unknown host: ' + specified + '. Choose one of ' + hosts.join(', '));
    return found;
  }
  for (const executable of parents) {
    const bundle = executable.match(/(?:^|\/)([^/]+)\.app\/Contents\//i);
    const found = clientId(bundle?.[1]) || clientId(path.win32.basename(executable).replace(/\.exe$/i, ''));
    if (found) return found;
  }
  const signals = new Set();
  // WorkBuddy can run chat commands in a detached shell without an app parent.
  if (env.WORKBUDDY_CONFIG_DIR || env.WORKBUDDY_RESOURCES_PATH ||
      (env.CODEBUDDY_CONFIG_DIR && path.win32.basename(env.CODEBUDDY_CONFIG_DIR) === '.workbuddy')) signals.add('workbuddy');
  if (env.CODEX_THREAD_ID) signals.add('codex');
  if (env.CURSOR_AGENT === '1') signals.add('cursor');
  const terminal = clientId(env.TERM_PROGRAM);
  if (terminal) signals.add(terminal);
  if (signals.size === 1) return [...signals][0];
  throw Error('Select the current client using --host <name>. Available: ' + hosts.join(', '));
}

export function parentExecutables() {
  const result = [];
  if (process.platform === 'win32') {
    // Inspect executable names only. Never collect command lines, prompts or credentials.
    const query = '$n='+process.ppid+'; for($i=0;$i -lt 18 -and $n -gt 0;$i++) {'+
      '$p=Get-CimInstance Win32_Process -Filter ("ProcessId="+$n) -Property Name,ParentProcessId; '+
      'if(!$p){break}; $p.Name; $n=$p.ParentProcessId}';
    try {
      return execFileSync('powershell.exe',['-NoProfile','-NonInteractive','-Command',query],
        {encoding:'utf8',windowsHide:true,timeout:5000,stdio:['ignore','pipe','ignore']}).split(/\r?\n/).filter(Boolean);
    } catch {return result;}
  }
  let pid = process.ppid;
  for (let depth = 0; pid > 1 && depth < 18; depth++) {
    let row;
    try {
      row = execFileSync('ps', ['-p', String(pid), '-o', 'ppid=', '-o', 'comm='],
        { encoding:'utf8', timeout:1500, stdio:['ignore', 'pipe', 'ignore'] }).trim();
    } catch { break; }
    const match = row.match(/^(\d+)\s+(.+)$/);
    if (!match) break;
    result.push(match[2]);
    const parent = Number(match[1]);
    if (parent === pid) break;
    pid = parent;
  }
  return result;
}
