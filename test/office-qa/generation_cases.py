"""Derived synthetic cases. These are regression inputs, never used as chat outputs."""
from pathlib import Path
from zipfile import ZipFile
import sys
from shutil import copyfile
from lxml import etree as ET

root=Path(sys.argv[1])
root.mkdir(parents=True,exist_ok=True)
fx=Path(__file__).resolve().parent/'fixtures'
def part(file,name,member,patch):
    with ZipFile(fx/('clean.'+file)) as z, ZipFile(root/(name+'.'+file),'x') as dst:
        for info in z.infolist():
            data=z.read(info.filename)
            if info.filename==member:
                xml=ET.fromstring(data)
                patch(xml)
                data=ET.tostring(xml,encoding='utf-8',xml_declaration=True,standalone=True)
            dst.writestr(info,data)

def styles(xml):
    for t in ['cellStyleXfs','cellStyles']:
        xml.remove(xml.find('{*}'+t))
def taller(xml):
    row=xml.findall('.//{*}tr')[1]
    node=row.find('{*}trPr/{*}trHeight')
    node.set(node.tag.split('}')[0]+'}val','120')
def geometry(xml):
    sp=xml.findall('.//{*}sp')[-1]
    sp.find('.//{*}cNvSpPr').set('txBox','1')
    off=sp.find('.//{*}xfrm/{*}off')
    off.set('x',str(712*12700))
    sp.find('.//{*}xfrm/{*}ext').set('cy',str(16*12700))
    props=sp.find('.//{*}bodyPr')
    for k in list(props.attrib):
        if k.endswith('Ins'):del props.attrib[k]
    for n in list(props):props.remove(n)
    props.set('wrap','square')
    ns='{http://schemas.openxmlformats.org/drawingml/2006/main}'
    style=sp.find('{*}spPr')
    for n in list(style):
        if n.tag.endswith(('Fill','}ln','}prstGeom')):style.remove(n)
    ET.SubElement(style,ns+'prstGeom',prst='rect')
    ET.SubElement(style,ns+'noFill')
    for n in sp.findall('{*}style'):sp.remove(n)
    for n in sp.findall('.//{*}pPr'):
        for v in list(n):n.remove(v)
part('docx','row','word/document.xml',taller)
# The real Kit export and the mutated template differ in their original style defaults.
copyfile(fx/'kit-native.xlsx',root/'style.xlsx')
part('xlsx','changed-render','xl/styles.xml',styles)
part('pptx','geometry','ppt/slides/slide1.xml',geometry)
