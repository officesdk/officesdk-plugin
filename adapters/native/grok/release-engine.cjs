const path=require('node:path');
const os=require('node:os');
const cfg=require('./engine-version.json');
const cache=path.join(os.homedir(),'.officesdk','office-kit');
exports.editor=path.join(cache,'editor',cfg.version);
exports.binary=path.join(cache,'kit',cfg.version,process.platform+'-'+process.arch,cfg.binary);
