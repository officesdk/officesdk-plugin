"""Read and write Microsoft's in-cell picture parts while preserving unrelated ZIP entries."""
import base64
import hashlib
import json
import posixpath
import re
import sys
from io import BytesIO
from pathlib import Path
from xml.dom import minidom as DOM
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
MIME = {'png':'image/png','jpeg':'image/jpeg','gif':'image/gif','bmp':'image/bmp'}
MAX_IMAGE = 24*1024*1024

def local(tag):return tag.rsplit('}',1)[-1]
def kids(x,tag):return [n for n in x.childNodes if n.nodeType==n.ELEMENT_NODE and n.localName==tag]
def append(doc,parent,tag,attrs=None):
    node=doc.createElement(tag)
    for key,value in (attrs or {}).items():node.setAttribute(key,str(value))
    parent.appendChild(node)
    return node
def file_xml(doc):return doc.toxml(encoding='UTF-8')
def resolve(part,target):
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(part),target))
def rel_file(part):return posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels')
def relationships(files,part):
    key=rel_file(part)
    return {r.get('Id'):resolve(part,r.get('Target','')) for r in ET.fromstring(files[key]) if r.get('TargetMode')!='External'} if key in files else {}
def sheets(files):
    part='xl/workbook.xml';rels=relationships(files,part)
    return {s.get('name'):rels[s.get('{'+NS_REL+'}id')] for s in ET.fromstring(files[part]).findall('.//{*}sheet')}
def sniff(data):
    if len(data)>MAX_IMAGE:raise ValueError('image_size')
    if data.startswith(b'\x89PNG\r\n\x1a\n'):return 'png'
    if data.startswith(b'\xff\xd8\xff'):return 'jpeg'
    if data.startswith((b'GIF87a',b'GIF89a')):return 'gif'
    if data.startswith(b'BM'):return 'bmp'
    raise ValueError('image_format')
def read_zip(path):
    with ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist())>512*1024*1024:raise ValueError('workbook_size')
        return {i.filename:z.read(i) for i in z.infolist()}
def rkey(files,path):return next((n for n in files if n.lower()==path.lower()),path)
def images(files):
    """Return pictures keyed by sheet name and cell, including WPS DISPIMG when present."""
    rich=rkey(files,'xl/richData/richValueRel.xml');values=rkey(files,'xl/richData/rdrichvalue.xml')
    meta=rkey(files,'xl/metadata.xml')
    vm_images={}
    if rich in files and values in files and meta in files:
        r=relationships(files,rich); rels=[r.get(n.get('{'+NS_REL+'}id')) for n in ET.fromstring(files[rich])]
        vals=list(ET.fromstring(files[values]))
        md=ET.fromstring(files[meta])
        types=[v.get('name') for v in md.findall('.//{*}metadataTypes/{*}metadataType')]
        blocks=next((list(n) for n in md.findall('{*}futureMetadata') if n.get('name')=='XLRICHVALUE'),[])
        for idx,record in enumerate(md.findall('{*}valueMetadata/{*}bk'),1):
            for rc in record.findall('{*}rc'):
                ty=int(rc.get('t',0))-1
                if ty<0 or ty>=len(types) or types[ty]!='XLRICHVALUE':continue
                rb=blocks[int(rc.get('v'))].find('.//{*}rvb')
                if rb is None:continue
                rich_value=vals[int(rb.get('i'))]
                v=rich_value.find('{*}v')
                if v is not None and v.text and v.text.isdigit() and int(v.text)<len(rels):
                    member=rels[int(v.text)]
                    if member and member in files:vm_images[idx]=files[member]
    wps={}
    cellpart=rkey(files,'xl/cellimages.xml')
    if cellpart in files:
        rr=relationships(files,cellpart)
        for pic in ET.fromstring(files[cellpart]).findall('.//{*}pic'):
            prop=pic.find('.//{*}cNvPr');blip=pic.find('.//{*}blip')
            if prop is not None and blip is not None:
                name=rr.get(blip.get('{'+NS_REL+'}embed'))
                if name in files:wps[prop.get('name')]=files[name]
    results={}
    for sheet,part in sheets(files).items():
        for c in ET.fromstring(files[part]).findall('.//{*}sheetData/{*}row/{*}c'):
            data=vm_images.get(int(c.get('vm','0')))
            f=c.find('{*}f')
            if data is None and f is not None:
                m=re.search(r'\bDISPIMG\(\s*"([^"]+)"',f.text or '',re.I)
                if m:data=wps.get(m[1])
            if data:sniff(data);results[sheet,c.get('r')]=data
    return results
def colnum(a):
    n=0
    for c in a:n=n*26+ord(c)-64
    return n
def relation(doc,typ,target):
    for child in kids(doc.documentElement,'Relationship'):
        if child.getAttribute('Type')==typ and child.getAttribute('Target')==target:return child.getAttribute('Id')
    used={n.getAttribute('Id') for n in kids(doc.documentElement,'Relationship')};i=1
    while 'rId'+str(i) in used:i+=1
    rid='rId'+str(i);append(doc,doc.documentElement,'Relationship',{'Id':rid,'Type':typ,'Target':target});return rid
def mark_cell(doc,address,index):
    m=re.fullmatch(r'([A-Z]{1,3})([1-9][0-9]{0,6})',address)
    if not m or colnum(m[1])>16384 or int(m[2])>1048576:raise ValueError('cell_address')
    data=doc.getElementsByTagNameNS('*','sheetData')[0]
    row=next((x for x in kids(data,'row') if x.getAttribute('r')==m[2]),None)
    if row is None:
        row=doc.createElement('row');row.setAttribute('r',m[2]);n=next((x for x in kids(data,'row') if int(x.getAttribute('r'))>int(m[2])),None);data.insertBefore(row,n)
    cell=next((x for x in kids(row,'c') if x.getAttribute('r')==address),None)
    if cell is None:
        cell=doc.createElement('c');cell.setAttribute('r',address);n=next((x for x in kids(row,'c') if colnum(re.match('[A-Z]+',x.getAttribute('r'))[0])>colnum(m[1])),None);row.insertBefore(cell,n)
    cell.setAttribute('t','e');cell.setAttribute('vm',str(index))
    for n in list(cell.childNodes):
        if n.nodeType==n.ELEMENT_NODE and n.localName in ['f','v','is']:cell.removeChild(n)
    val=doc.createElement('v');val.appendChild(doc.createTextNode('#VALUE!'))
    extension=next(iter(kids(cell,'extLst')),None);cell.insertBefore(val,extension)
def merge(source,staged):
    before=read_zip(source);out=read_zip(staged);expected=images(before)
    if not expected:
        raise ValueError('unknown_rich_metadata')
    current=images(out)
    if current==expected:return
    if current:raise ValueError('partial_native_rich_metadata')
    # Preserve the original rich data tables exactly, including all namespaces and type declarations.
    source_sheets=sheets(before);target_sheets=sheets(out)
    workbook_rels='xl/_rels/workbook.xml.rels';content_types='[Content_Types].xml'
    types=DOM.parseString(out[content_types]);source_types=DOM.parseString(before[content_types])
    target_rels=DOM.parseString(out[workbook_rels]);source_rels=DOM.parseString(before[workbook_rels])
    managed={n for n in before if n.lower().startswith('xl/richdata/') or n.lower() in ('xl/metadata.xml','xl/cellimages.xml','xl/_rels/cellimages.xml.rels')}
    if any(n in out and out[n]!=before[n] for n in managed):
        raise ValueError('existing_rich_metadata_needs_merge')
    extra_media=set()
    for n in managed:
        if not n.endswith('.rels'):out[n]=before[n];continue
        part=posixpath.join(posixpath.dirname(posixpath.dirname(n)),posixpath.basename(n)[:-5])
        doc=DOM.parseString(before[n])
        for r in kids(doc.documentElement,'Relationship'):
            if r.getAttribute('TargetMode')=='External':raise ValueError('external_rich_relationship')
            member=resolve(part,r.getAttribute('Target'))
            if member in managed:continue
            if not member.startswith('xl/media/') or member not in before:raise ValueError('unsupported_rich_relationship')
            data=before[member];fmt=sniff(data);dest=member
            if dest in out and out[dest]!=data:dest='xl/media/cell-'+hashlib.sha256(data).hexdigest()+'.'+fmt
            out[dest]=data;extra_media.add(dest);r.setAttribute('Target',posixpath.relpath(dest,posixpath.dirname(part)))
        out[n]=file_xml(doc)
    for r in kids(source_rels.documentElement,'Relationship'):
        if resolve('xl/workbook.xml',r.getAttribute('Target')) in managed:
            relation(target_rels,r.getAttribute('Type'),r.getAttribute('Target'))
    for item in source_types.documentElement.childNodes:
        if item.nodeType!=item.ELEMENT_NODE:continue
        if item.localName=='Override' and item.getAttribute('PartName').lstrip('/') in managed:
            if not any(x.getAttribute('PartName')==item.getAttribute('PartName') for x in kids(types.documentElement,'Override')):
                types.documentElement.appendChild(types.importNode(item,True))
    for dest in extra_media:
        extension=dest.rsplit('.',1)[-1];mime=MIME[sniff(out[dest])]
        if not any(x.getAttribute('Extension').lower()==extension.lower() for x in kids(types.documentElement,'Default')):
            append(types,types.documentElement,'Default',{'Extension':extension,'ContentType':mime})
    for sheet,source_part in source_sheets.items():
        original=ET.fromstring(before[source_part])
        refs=[c for c in original.findall('.//{*}sheetData/{*}row/{*}c') if c.get('cm') or c.get('vm') or (sheet,c.get('r')) in expected]
        if not refs:continue
        if sheet not in target_sheets:raise ValueError('sheet_mapping_changed')
        dest=target_sheets[sheet];doc=DOM.parseString(out[dest])
        for cell in refs:
            address=cell.get('r')
            if (sheet,address) not in expected or not cell.get('vm'):raise ValueError('mixed_metadata_or_unsupported_picture')
            encountered=next((c for c in doc.getElementsByTagNameNS('*','c') if c.getAttribute('r')==address),None)
            if encountered is not None:
                values=kids(encountered,'v');text=''.join(v.data for e in values for v in e.childNodes if v.nodeType==v.TEXT_NODE)
                if text not in ('','#VALUE!') or kids(encountered,'f') or kids(encountered,'is'):raise ValueError('image_cell_changed')
            mark_cell(doc,address,int(cell.get('vm')))
        out[dest]=file_xml(doc)
    out[content_types]=file_xml(types);out[workbook_rels]=file_xml(target_rels)
    if images(out)!=expected:raise ValueError('image_check_failed')
    temp=Path(staged).with_suffix('.validated.xlsx')
    with ZipFile(temp,'w',ZIP_DEFLATED) as z:
        for name,data in out.items():z.writestr(name,data)
    temp.replace(staged)
def main():
    op,source=sys.argv[1:3]
    if op=='inspect':
        records=images(read_zip(source))
        print(json.dumps([{'sheet':sheet,'cell':cell,'bytes':base64.b64encode(data).decode(),'mime':MIME[sniff(data)]} for (sheet,cell),data in records.items()]))
    elif op=='check':
        with ZipFile(source) as z:
            contains=any(n.lower() in ('xl/cellimages.xml','xl/richdata/richvaluerel.xml') for n in z.namelist())
        sys.exit(2 if contains else 0)
    elif op=='merge':merge(source,sys.argv[3])
if __name__=='__main__':main()
