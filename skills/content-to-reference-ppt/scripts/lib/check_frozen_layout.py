#!/usr/bin/env python3
"""Read-only check for text-only edits after a PPTX visual baseline is frozen."""
import argparse
import hashlib
import json
import re
from pathlib import Path
import xml.etree.ElementTree as ET
from zipfile import ZipFile, BadZipFile

DRAWING='http://schemas.openxmlformats.org/drawingml/2006/main'
SLIDE=re.compile(r'ppt/slides/slide\d+\.xml$')
FROZEN_PREFIXES=('ppt/media/','ppt/slideMasters/','ppt/slideLayouts/','ppt/theme/')

def without_text(blob):
    root=ET.fromstring(blob)
    for element in root.iter('{'+DRAWING+'}t'):
        element.text=''
    return ET.tostring(root,encoding='utf-8')

def check(baseline,candidate):
    issues=[]
    with ZipFile(baseline) as old,ZipFile(candidate) as new:
        os=set(old.namelist());ns=set(new.namelist())
        oldslides={n for n in os if SLIDE.fullmatch(n)}
        newslides={n for n in ns if SLIDE.fullmatch(n)}
        if oldslides!=newslides:
            issues.append({'type':'slide_set_changed','removed':sorted(oldslides-newslides),'added':sorted(newslides-oldslides)})
        pages=[]
        for name in sorted(oldslides&newslides,key=lambda n:int(re.search(r'slide(\d+)',n).group(1))):
            unchanged=without_text(old.read(name))==without_text(new.read(name))
            pages.append({'slide_part':name,'all_xml_except_text_equal':unchanged})
            if not unchanged:issues.append({'type':'page_layout_or_text_style_changed','part':name})
            rel=name.replace('/slides/','/slides/_rels/')+'.rels'
            if (rel in os)!=(rel in ns) or (rel in os and old.read(rel)!=new.read(rel)):
                issues.append({'type':'slide_dependencies_changed','part':rel})
        for name in sorted({n for n in os|ns if n.startswith(FROZEN_PREFIXES)}):
            if name not in os or name not in ns or old.read(name)!=new.read(name):
                issues.append({'type':'asset_master_layout_or_theme_changed','part':name})
        name='ppt/presentation.xml'
        if old.read(name)!=new.read(name):
            issues.append({'type':'presentation_size_order_or_settings_changed','part':name})
    return {'status':'fail' if issues else 'pass','baseline':str(baseline),'candidate':str(candidate),
            'pages':pages,'issues':issues,
            'limits':['不判断参考选型与视觉相似度','不核验数字或条款含义','不检查实际换行遮挡与字体替代','演讲备注允许更新，需另行核对其事实'],
            'baseline_sha256':hashlib.sha256(baseline.read_bytes()).hexdigest(),
            'candidate_sha256':hashlib.sha256(candidate.read_bytes()).hexdigest()}

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--baseline',type=Path,required=True)
    parser.add_argument('--candidate',type=Path,required=True)
    parser.add_argument('--output',type=Path,required=True)
    args=parser.parse_args()
    if args.output.exists():parser.exit(2,'输出已存在，禁止覆盖。\n')
    try:
        result=check(args.baseline,args.candidate)
    except (OSError,BadZipFile,ET.ParseError,KeyError) as e:
        parser.exit(2,'检查未完成：'+str(e)+'\n')
    with args.output.open('x',encoding='utf-8') as f:json.dump(result,f,ensure_ascii=False,indent=2)
    print(json.dumps({'status':result['status'],'pages':len(result['pages']),'issue_count':len(result['issues']),'output':str(args.output)},ensure_ascii=False))
    return 0 if result['status']=='pass' else 1

if __name__=='__main__':raise SystemExit(main())
