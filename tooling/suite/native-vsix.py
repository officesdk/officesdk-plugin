"""Produce the OfficeSDK editor extension with stable zip metadata."""
from pathlib import Path
import sys
from xml.etree.ElementTree import Element, SubElement, tostring
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
root, destination=map(Path,sys.argv[1:])
contents=Element('Types',xmlns='http://schemas.openxmlformats.org/package/2006/content-types')
files=sorted(p for p in root.rglob('*') if p.is_file() and p.name!='.vsixmanifest')
for ext in sorted({p.suffix[1:].lower() for p in files if p.suffix}):
    SubElement(contents,'Default',Extension=ext,ContentType='application/octet-stream')
SubElement(contents,'Override',PartName='/extension.vsixmanifest',ContentType='text/xml')
with ZipFile(destination,'w') as zip:
    def add(name,data,mode=0o644):
        info=ZipInfo(name)
        info.create_system=3
        info.external_attr=(0o100000|mode)<<16
        zip.writestr(info,data,compress_type=ZIP_DEFLATED)
    add('[Content_Types].xml',tostring(contents,encoding='utf-8'))
    add('extension.vsixmanifest',(root/'.vsixmanifest').read_bytes())
    for file in files:
        if file.is_symlink() or file.name=='.DS_Store' or file.suffix in ['.pyc','.map']:raise ValueError(file)
        data=file.read_bytes()
        if file.suffix in ['.js','.mjs','.cjs','.py','.json','.md'] and any(x in data for x in [b'/var/folders/',(str(Path.home())+'/').encode(),b'1.0.2-local.5']):raise ValueError('Workstation metadata in '+str(file.relative_to(root)))
        add('extension/'+file.relative_to(root).as_posix(),data,0o755 if file.stat().st_mode & 0o111 else 0o644)
