import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
const run=promisify(execFile);
// The first cell can be a large title. Use the workbook's built-in Normal style.
export async function workbookFontPoints(file) {
  if(!/\.xlsx$/i.test(file??''))return;
  const script=`import sys, zipfile, xml.etree.ElementTree as ET
with zipfile.ZipFile(sys.argv[1]) as z:
    entry=z.getinfo('xl/styles.xml')
    if entry.file_size>8*1024*1024: sys.exit(0)
    root=ET.fromstring(z.read(entry))
    styles=root.findall('{*}cellStyles/{*}cellStyle')
    normal=next((s for s in styles if s.get('builtinId')=='0' or s.get('name')=='Normal'),None)
    xfs=root.findall('{*}cellStyleXfs/{*}xf')
    xf=xfs[int(normal.get('xfId','0')) if normal is not None else 0]
    fonts=root.findall('{*}fonts/{*}font')
    print(fonts[int(xf.get('fontId','0'))].find('{*}sz').get('val'))`;
  try{
    const {stdout}=await run('python3',['-c',script,file],{timeout:3000,maxBuffer:16384});
    const points=Number(stdout);if(points>0&&points<=409)return points;
  }catch{/* The editor's selected font is the fallback for files without a Normal style. */}
}
