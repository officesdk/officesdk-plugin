// Guides carry no registration state. Only the host can confirm a usable editor.
const steps = {
  dsh: ['先打开一次 DeepSeek Harness，保存文件并完全退出，再从系统终端安装。重开后在「插件」中确认 OfficeSDK 已启用。',
    'Launch DeepSeek Harness once, save your files and quit it completely before installing from a system terminal. Reopen it and check OfficeSDK under Plugins.'],
  workbuddy: ['在系统终端运行安装命令。看到「已完成插件登记」后保存文件，完全退出并重开 WorkBuddy，在插件列表确认 OfficeSDK 已启用。',
    'Run the installer in a system terminal. Once registration is confirmed, save your work, quit and reopen WorkBuddy, and check that OfficeSDK is enabled.'],
  hermes: ['在「设置 → 插件」打开 OfficeSDK 桌面插件。若没有面板，在命令面板执行 Reload desktop plugins。',
    'Enable the OfficeSDK desktop plugin in Settings → Plugins. If its panel is missing, run Reload desktop plugins.'],
  kimi: ['在 Kimi 的个人插件页找到 OfficeSDK，按提示更新并启用。','Find OfficeSDK on the Kimi personal plugins page, update it if prompted, and enable it.'],
  doubao: ['在「豆包工作 → 插件 · 技能 → 上传个人插件」选择安装器输出的 ZIP，无需解压，确认导入并启用。',
    'In Doubao Work, go to 插件 · 技能 → 上传个人插件. Select the ZIP as downloaded, confirm import, then enable it.'],
  qwen: ['在「千问办公 → 技能 · 扩展 → 专家套件 → 本地安装」选择安装器输出的 ZIP，无需解压，确认导入并启用。',
    'In Qwen Work, go to 技能 · 扩展 → 专家套件 → 本地安装. Select the ZIP as downloaded, confirm import, then enable it.'],
};
for (const host of ['cursor', 'grok']) steps[host] = [
  '在要使用的项目目录运行安装命令，或用 --project 指定项目路径。重开同一工作区，在扩展列表确认 OfficeSDK 已启用。',
  'Run the installer from your project or specify its path with --project. Reopen the same workspace and check that the OfficeSDK extension is enabled.'];
for (const host of ['antigravity','minimax','codex','zcode']) steps[host] = [
  '保存工作并重开客户端，在插件管理中找到 OfficeSDK，确认已启用。','Save your work and reopen the app. Check that OfficeSDK is enabled in the plugin manager.'];

export function verification(en) {
  return en ? 'In a new chat, send “Use OfficeSDK to create a new Excel file and put OK in A1.” Open the file card if needed. Check for an editable grid with OK in A1. If missing, check plugin access and share the exact error, without credentials.'
    : '新建对话，发送「请用 OfficeSDK 新建一个 Excel 文件，在 A1 写入 OK」。如出现文件卡片，点击打开。看到可编辑的表格且 A1 显示 OK 才算验证通过。若未出现，请检查插件权限，并提供去掉密钥的错误提示。';
}
export function guide(host, en=false) {
  return steps[host][Number(en)] + '\n' + verification(en);
}
export function terminal(en=false, platform=process.platform) {
  return platform==='win32' ? (en?'Open PowerShell from the Windows Start menu.':'从 Windows 开始菜单打开 PowerShell。')
    : (en?'Open Terminal from Spotlight (⌘ Space).':'按 ⌘ 空格，搜索并打开「终端」。');
}
export function installerCommand(host,version) {
  return (process.platform==='win32'?'npx.cmd':'npx')+' --yes @officesdk/officesdk-plugin@'+version+' --host '+host;
}
export const english = /^en/i.test(process.env.LC_ALL || process.env.LC_MESSAGES || process.env.LANG || Intl.DateTimeFormat().resolvedOptions().locale);

export function hostPrerequisite(host, en=english) {
  if (process.platform!=='win32' || !['hermes','kimi','doubao','qwen'].includes(host)) return '';
  return en ? 'This client needs an isolated editor process that allows local loopback and blocks external connections. If unavailable, ask your administrator to configure it before using OfficeSDK.'
    : '此客户端需要允许本机回环、禁止外网的编辑器隔离环境。如当前环境不支持，请联系管理员配置后再使用 OfficeSDK。';
}
