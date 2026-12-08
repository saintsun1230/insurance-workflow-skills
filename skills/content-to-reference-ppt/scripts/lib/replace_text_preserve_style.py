#!/usr/bin/env python3
"""Execute explicit native-text edits without changing an approved PPTX layout."""
import argparse,hashlib,json
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from check_frozen_layout import check

def shapes_by_path(shapes):
    result={}
    def visit(items,prefix=()):
        for index,shape in enumerate(items):
            path=prefix+(index,);result[path]=shape
            if shape.shape_type==MSO_SHAPE_TYPE.GROUP:visit(shape.shapes,path)
    visit(shapes)
    return result

def replace(baseline,plan,output):
    if output.exists():raise FileExistsError('输出已存在，禁止覆盖')
    digest=hashlib.sha256(baseline.read_bytes()).hexdigest()
    if plan.get('baseline_sha256')!=digest:raise ValueError('基线哈希不符，禁止改错版本')
    pages=plan.get('slides')
    if not isinstance(pages,list) or not pages:raise ValueError('plan.slides须为非空数组')
    prs=Presentation(baseline);seen=set();touched=[]
    for item in pages:
        page=item['page']
        if not isinstance(page,int) or page<1 or page>len(prs.slides):raise ValueError('页号超范围')
        if page in seen:raise ValueError('页面计划重复')
        seen.add(page);slide=prs.slides[page-1];shapes=shapes_by_path(slide.shapes);locations=set()
        for edit in item.get('edits',[]):
            if 'shape_path' in edit:
                path=edit['shape_path']
                if not isinstance(path,list) or not path or not all(isinstance(x,int) and x>=0 for x in path):raise ValueError('shape_path无效')
                path=tuple(path);shape=shapes[path]
                if 'shape_id' in edit and shape.shape_id!=edit['shape_id']:raise ValueError('路径对象编号不匹配')
            else:
                matches=[(path,shape) for path,shape in shapes.items() if shape.shape_id==edit['shape_id']]
                if len(matches)!=1:raise ValueError('对象编号缺失或重复，请使用shape_path')
                path,shape=matches[0]
            location=(path,edit['paragraph'],edit['run'])
            if location in locations:raise ValueError('同一文字位置重复修改')
            locations.add(location)
            if not all(isinstance(x,int) and x>=0 for x in location[1:]):raise ValueError('位置索引无效')
            if not shape.has_text_frame:raise ValueError('严格工具仅支持原生文本框／形状文字')
            run=shape.text_frame.paragraphs[location[1]].runs[location[2]]
            if run.text!=edit['expected']:raise ValueError(f'第{page}页旧文字不匹配')
            value=edit['text']
            if not isinstance(value,str) or any(c in value for c in '\n\r\v'):raise ValueError('新run不得含换行；结构适配另行处理')
            run.text=value
        if 'notes' in item:
            if not isinstance(item['notes'],str):raise ValueError('notes必须为字符串')
            slide.notes_slide.notes_text_frame.text=item['notes']
        touched.append({'page':page,'edits':len(locations)})
    import io,tempfile
    buffer=io.BytesIO();prs.save(buffer)
    with tempfile.TemporaryDirectory(prefix='ppt-text-check-') as tmp:
        candidate=Path(tmp)/'candidate.pptx';candidate.write_bytes(buffer.getvalue())
        result=check(baseline,candidate)
        if result['status']!='pass':raise ValueError('改变了冻结结构：'+json.dumps(result['issues'],ensure_ascii=False))
    with output.open('xb') as f:f.write(buffer.getvalue())
    return {'output':str(output),'pages':len(prs.slides),'touched':touched,'frozen_layout':'pass','baseline_sha256':digest}

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--baseline',type=Path,required=True);p.add_argument('--plan',type=Path,required=True);p.add_argument('--output',type=Path,required=True)
    a=p.parse_args()
    try:
        result=replace(a.baseline,json.loads(a.plan.read_text()),a.output)
        print(json.dumps(result,ensure_ascii=False));return 0
    except (ValueError,OSError,KeyError,IndexError) as e:p.exit(2,str(e)+'\n')

if __name__=='__main__':raise SystemExit(main())
