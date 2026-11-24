"""Add native Excel rich-text red markers; Artifact Tool has no rich-text authoring API."""
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ET.register_namespace('',NS)


def patch(workbook_path,manifest_path):
    path=Path(workbook_path)
    items=json.loads(Path(manifest_path).read_text(encoding='utf-8'))
    if not items:return
    with zipfile.ZipFile(path) as z:files={n:z.read(n) for n in z.namelist()}
    workbook=ET.fromstring(files['xl/workbook.xml'])
    rels=ET.fromstring(files['xl/_rels/workbook.xml.rels'])
    targets={r.attrib['Id']:r.attrib['Target'] for r in rels}
    sheets={s.attrib['name']:targets[s.attrib[f'{{{REL}}}id']] for s in workbook.find(f'{{{NS}}}sheets')}
    docs={}
    for item in items:
        target=sheets[item['sheet']]
        name=target.lstrip('/') if target.startswith('/') else 'xl/'+target
        if name not in docs:docs[name]=ET.fromstring(files[name])
        cell=docs[name].find(f".//{{{NS}}}c[@r='{item['cell']}']")
        if cell is None or cell.find(f'{{{NS}}}f') is not None:raise ValueError('红字目标单元格缺失或为公式')
        for child in list(cell):
            if child.tag in (f'{{{NS}}}v',f'{{{NS}}}is'):cell.remove(child)
        cell.set('t','inlineStr');inline=ET.SubElement(cell,f'{{{NS}}}is')
        for text in re.split(r'(缺卡[（(][^）)]*[）)];?)',item['text']):
            if not text:continue
            run=ET.SubElement(inline,f'{{{NS}}}r');properties=ET.SubElement(run,f'{{{NS}}}rPr')
            ET.SubElement(properties,f'{{{NS}}}rFont',{'val':item.get('font_name','Microsoft YaHei')})
            ET.SubElement(properties,f'{{{NS}}}sz',{'val':str(item.get('font_size',10))})
            ET.SubElement(properties,f'{{{NS}}}color',{'rgb':'FFFF0000' if text.startswith('缺卡') else 'FF000000'})
            t=ET.SubElement(run,f'{{{NS}}}t',{'{http://www.w3.org/XML/1998/namespace}space':'preserve'});t.text=text
    for name,doc in docs.items():files[name]=ET.tostring(doc,encoding='utf-8',xml_declaration=True)
    temp=path.with_suffix('.red.tmp')
    with zipfile.ZipFile(temp,'w',zipfile.ZIP_DEFLATED) as z:
        for name,body in files.items():z.writestr(name,body)
    temp.replace(path)


if __name__=='__main__':patch(*sys.argv[1:])
