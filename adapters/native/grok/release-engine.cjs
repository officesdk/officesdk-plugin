const path=require('node:path');
const os=require('node:os');
const cfg=require('./engine-version.json');
const cache=path.join(os.homedir(),'.officesdk','office-kit');
exports.editor=path.join(cache,'editor',cfg.version);
const platform = process.platform + '-' + process.arch;
const binary = cfg.binaries[platform];
if (!binary) throw Error('No OfficeSDK engine for ' + platform);
exports.binary = path.join(cache, 'kit', cfg.version, platform, binary);
