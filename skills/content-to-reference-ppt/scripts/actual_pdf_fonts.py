#!/usr/bin/env python3
"""Audit extracted PDF glyph-font names against explicitly styled PPT runs.
This does not prove visible glyph correctness or recipient-machine rendering.
"""
from pathlib import Path
from collections import Counter
from difflib import SequenceMatcher
import argparse,hashlib,json,re,unicodedata,statistics,datetime
from pptx import Presentation
from pptx.oxml.ns import qn
from pdfminer.high_level import extract_pages
from pdfminer.layout import LTChar

VERSION='candidate-1.2'
EMU_PER_PT=12700

def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def normalize_pdf_font(n):
    if isinstance(n,bytes):n=n.decode('latin1')
    return re.sub(r'^[A-Z]{6}\+','',str(n).lstrip('/'))
def nonspace(s):return ''.join(c for c in s if not c.isspace())
def severity(values):return 'mismatch' if 'mismatch' in values else 'unknown' if 'unknown' in values else 'verified'
def iter_chars(item):
    if isinstance(item,LTChar):yield item
    elif hasattr(item,'__iter__'):
        for child in item:yield from iter_chars(child)
def explicit_typeface(rpr,key):
    element=rpr.find(qn('a:'+key)) if rpr is not None else None
    return element.get('typeface') if element is not None else None

def script(c):
    if unicodedata.bidirectional(c) in {'R','AL','AN'}:return 'complex'
    if unicodedata.east_asian_width(c) in {'W','F'} or 0x3040<=ord(c)<=0x30ff or 0x4e00<=ord(c)<=0x9fff:return 'east_asian'
    return 'latin'

def validate_aliases(path):
    if path is None:return {},[]
    data=json.loads(Path(path).read_text());assert data.get('schema_version')==1,'字体映射schema_version须为1'
    found={};entries=data.get('aliases',[])
    if not isinstance(entries,list):raise ValueError('aliases须为列表')
    for item in entries:
        name=item.get('pdf_font');family=item.get('ppt_family');bold=item.get('bold')
        if not isinstance(name,str) or not name or normalize_pdf_font(name)!=name:raise ValueError('pdf_font须是不带subset前缀的实际字体名')
        if not isinstance(family,str) or not family or family.startswith('+'):raise ValueError('ppt_family须为明确字体名')
        if type(bold) is not bool:raise ValueError('bold须为已核实的true/false')
        if not item.get('evidence'):raise ValueError('每项映射须有实际核验依据，不能默认等同')
        names=item.get('ppt_family_names',[family])
        if not isinstance(names,list) or not names or any(not isinstance(n,str) or not n or n.startswith('+') for n in names) or family not in names:raise ValueError('ppt_family_names须为同一face已核的明确族名列表，含规范族名；不得泛化合并')
        if len(names)!=len(set(names)):raise ValueError('字体族名别名重复')
        if name in found:raise ValueError('同一PDF字体不允许重复/冲突映射：'+name)
        found[name]={**item,'ppt_family_names':names}
    return found,entries

def ppt_pages(path):
    prs=Presentation(path);pages=[]
    def walk(shapes,parent=None):
        for sh in shapes:
            if hasattr(sh,'shapes'):
                yield from walk(sh.shapes,sh.shape_id)
            else:yield sh,parent
    for index,slide in enumerate(prs.slides,1):
        shapes=[];other=[];run_stats=Counter();bullets=[]
        for sh,parent in walk(slide.shapes):
            if sh.has_table:other.append({'shape_id':sh.shape_id,'reason':'table_cell_geometry_and_inheritance_not_implemented'})
            if sh.has_chart:other.append({'shape_id':sh.shape_id,'reason':'chart_text_and_font_style_not_implemented'})
            if not sh.has_text_frame:continue
            chars=[];run_info=[];shape_reasons=[]
            if parent is not None:shape_reasons.append('group_transform_not_resolved')
            if sh.rotation:shape_reasons.append('rotated_text_not_resolved')
            bodypr=sh.text_frame._txBody.bodyPr
            if bodypr.get('vert') not in {None,'horz'}:shape_reasons.append('vertical_text_not_resolved')
            for para_i,para in enumerate(sh.text_frame.paragraphs):
                pr=para._p.pPr
                bf=pr.find(qn('a:buFont')) if pr is not None else None;bc=pr.find(qn('a:buChar')) if pr is not None else None
                if bf is not None or bc is not None:
                    bullets.append({'shape_id':sh.shape_id,'paragraph':para_i,'font':bf.get('typeface') if bf is not None else None,'source_char':bc.get('char') if bc is not None else None,'status':'unknown','reason':'bullet_font_declared_but_symbol_encoding_and_inherited_weight_require_review'})
                if len(para._p.findall(qn('a:fld'))):shape_reasons.append('field_text_not_resolved')
                for run_i,run in enumerate(para.runs):
                    rp=run._r.rPr;latin=explicit_typeface(rp,'latin');ea=explicit_typeface(rp,'ea');cs=explicit_typeface(rp,'cs');bold=run.font.bold
                    info={'paragraph':para_i,'run':run_i,'sample':run.text[:60],'explicit_run_font_name':run.font.name,'explicit_latin':latin,'explicit_east_asian':ea,'explicit_complex':cs,'explicit_bold':bold,'length_nonspace':len(nonspace(run.text))};run_info.append(info)
                    run_stats[(run.font.name,bold,ea)]+=len(nonspace(run.text))
                    for c in run.text:
                        if c.isspace():continue
                        kind=script(c);reasons=list(shape_reasons)
                        family=ea if kind=='east_asian' else latin
                        if kind=='complex':family=None;reasons.append('complex_script_not_resolved')
                        elif not family:reasons.append('east_asian_override_or_inheritance_unknown' if kind=='east_asian' else 'latin_font_inheritance_unknown')
                        elif family.startswith('+'):reasons.append('theme_font_token_not_resolved');family=None
                        if bold is None:reasons.append('bold_inheritance_unknown')
                        if rp is not None and rp.get('baseline') not in {None,'0'}:reasons.append('superscript_or_subscript_not_aligned')
                        chars.append({'char':c,'family':family,'bold':bold,'script':kind,'paragraph':para_i,'run':run_i,'unknown_reasons':sorted(set(reasons))})
            if chars:
                shapes.append({'shape_id':sh.shape_id,'name':sh.name,'bounds_pt':[sh.left/EMU_PER_PT,sh.top/EMU_PER_PT,sh.width/EMU_PER_PT,sh.height/EMU_PER_PT],'chars':chars,'runs':run_info,'shape_unknown_reasons':sorted(set(shape_reasons))})
        pages.append({'page':index,'shapes':shapes,'unresolved_objects':other,'bullet_declarations':bullets,'explicit_run_font_statistics':[{'font':k[0],'bold':k[1],'east_asian':k[2],'nonspace_characters':v} for k,v in run_stats.items()]})
    return prs.slide_width/EMU_PER_PT,prs.slide_height/EMU_PER_PT,pages

def pdf_pages(path):
    pages=[]
    for i,page in enumerate(extract_pages(str(path)),1):
        records=[]
        for idx,c in enumerate(iter_chars(page)):
            t=c.get_text();name=normalize_pdf_font(c.fontname)
            # A cid token or replacement char cannot establish a source-character match.
            invalid='(cid:' in t or '\ufffd' in t
            for j,ch in enumerate(t):
                if ch.isspace():continue
                records.append({'id':f'{i}:{idx}:{j}','char':ch,'font_raw':c.fontname,'font_normalized':name,'bbox':list(c.bbox),'baseline':float(c.matrix[5]),'pdf_size':float(c.size),'decode_unknown':invalid})
        fonts={}
        for r in records:
            v=fonts.setdefault(r['font_normalized'],{'normalized_name':r['font_normalized'],'raw_names':set(),'characters':0,'sample':''});v['raw_names'].add(r['font_raw']);v['characters']+=1
            if len(v['sample'])<60:v['sample']+=r['char']
        for v in fonts.values():v['raw_names']=sorted(v['raw_names'])
        pages.append({'page':i,'width_pt':float(page.width),'height_pt':float(page.height),'characters':records,'actual_fonts':list(fonts.values())})
    return pages

def reading_order(items):
    lines=[]
    for r in sorted(items,key=lambda z:(-z['baseline'],z['bbox'][0])):
        line=next((v for v in lines if abs(v['baseline']-r['baseline'])<=1.5),None)
        if line is None:line={'baseline':r['baseline'],'items':[]};lines.append(line)
        line['items'].append(r)
    return [r for line in sorted(lines,key=lambda v:-v['baseline']) for r in sorted(line['items'],key=lambda v:v['bbox'][0])]

def check_fonts(pptx_path,pdf_path,aliases_path=None):
    pptx_path=Path(pptx_path);pdf_path=Path(pdf_path)
    if pptx_path.suffix.lower()!='.pptx' or pdf_path.suffix.lower()!='.pdf':raise ValueError('输入须为PPTX与其实际渲染PDF')
    aliases,alias_entries=validate_aliases(aliases_path)
    width,height,source=ppt_pages(pptx_path);pdf=pdf_pages(pdf_path);pages=[]
    for index in range(max(len(source),len(pdf))):
        if index>=len(source) or index>=len(pdf):pages.append({'page':index+1,'font_result':'unknown','reason':'page_count_mismatch'});continue
        sp,dp=source[index],pdf[index];findings=[];owned={};shape_results=[]
        if abs(width-dp['width_pt'])>1 or abs(height-dp['height_pt'])>1:findings.append({'result':'unknown','reason':'page_dimensions_mismatch'})
        for sh in sp['shapes']:
            x,y,w,h=sh['bounds_pt'];bottom=height-y-h;top=height-y
            candidates=[r for r in dp['characters'] if x-1<=(r['bbox'][0]+r['bbox'][2])/2<=x+w+1 and bottom-1<=(r['bbox'][1]+r['bbox'][3])/2<=top+1]
            candidates=reading_order(candidates);expected=sh['chars'];et=''.join(c['char'] for c in expected);ot=''.join(c['char'] for c in candidates)
            sm=SequenceMatcher(None,et,ot,autojunk=False);matched=[];si=set();pi=set()
            for a,z,n in sm.get_matching_blocks():
                for k in range(n):matched.append((a+k,z+k));si.add(a+k);pi.add(z+k)
            results=[];comparison=[]
            if sh['shape_unknown_reasons']:results.append('unknown')
            for a,z in matched:
                e,r=expected[a],candidates[z];reason=[];status='verified';actual=aliases.get(r['font_normalized'])
                if r['id'] in owned:status='unknown';reason.append('overlapping_shape_assignment_ambiguous')
                else:owned[r['id']]=sh['shape_id']
                if e['unknown_reasons']:status='unknown';reason+=e['unknown_reasons']
                if r['decode_unknown']:status='unknown';reason.append('pdf_character_decode_unknown')
                if actual is None:status='unknown';reason.append('pdf_font_alias_not_verified')
                elif e['family'] is not None:
                    if e['family'] not in actual['ppt_family_names'] or (e['bold'] is not None and actual['bold']!=e['bold']):status='mismatch';reason.append('actual_family_or_weight_differs_from_explicit_source')
                results.append(status);comparison.append({'source_char_index':a,'pdf_char_id':r['id'],'char':e['char'],'expected_family':e['family'],'expected_bold':e['bold'],'actual_pdf_font':r['font_normalized'],'mapped_actual':{'family':actual['ppt_family'],'verified_family_names':actual['ppt_family_names'],'bold':actual['bold']} if actual else None,'result':status,'reasons':sorted(set(reason))})
            us=[{'index':i,'char':e['char'],'family':e['family'],'reasons':e['unknown_reasons']} for i,e in enumerate(expected) if i not in si]
            up=[r['id'] for i,r in enumerate(candidates) if i not in pi]
            if us or up:results.append('unknown')
            if not comparison:results.append('unknown')
            shape_results.append({'shape_id':sh['shape_id'],'name':sh['name'],'font_result':severity(results),'expected_text':et,'pdf_text_in_shape_bounds':ot,'exact_text_alignment':et==ot,'unmatched_source_characters':us,'unmatched_pdf_character_ids':up,'source_runs':sh['runs'],'geometry_or_style_unknown_reasons':sh['shape_unknown_reasons'],'character_comparisons':comparison})
        # Wide source text boxes may geometrically cover a separate, exact page-number
        # box. Explain an extra character only when a DIFFERENT owner has exact text
        # alignment and verified fonts. Unowned/ambiguous/unverified characters stay unknown.
        initially_verified={v['shape_id'] for v in shape_results if v['font_result']=='verified' and v['exact_text_alignment']}
        for sr in shape_results:
            explained=[cid for cid in sr['unmatched_pdf_character_ids'] if owned.get(cid) is not None and owned[cid]!=sr['shape_id'] and owned[cid] in initially_verified]
            unresolved=[cid for cid in sr['unmatched_pdf_character_ids'] if cid not in explained]
            sr['characters_explained_by_other_exact_shapes']=[{'pdf_char_id':cid,'owner_shape_id':owned[cid]} for cid in explained]
            sr['unresolved_pdf_characters_inside_bounds']=unresolved
            statuses=[c['result'] for c in sr['character_comparisons']]
            if sr['unmatched_source_characters'] or unresolved or sr['geometry_or_style_unknown_reasons'] or not statuses:statuses.append('unknown')
            sr['font_result']=severity(statuses)
        unassigned=[r for r in dp['characters'] if r['id'] not in owned]
        if unassigned:findings.append({'result':'unknown','reason':'pdf_characters_not_uniquely_attributed_to_explicit_runs','count':len(unassigned)})
        if sp['bullet_declarations']:findings.append({'result':'unknown','reason':'bullet_symbol_encoding_or_weight_needs_review'})
        if sp['unresolved_objects']:findings.append({'result':'unknown','reason':'source_objects_not_implemented'})
        if not dp['characters']:findings.append({'result':'unknown','reason':'no_extractable_pdf_characters_image_or_outline_text_not_verifiable'})
        values=[r['font_result'] for r in shape_results]+[r['result'] for r in findings]
        pages.append({'page':index+1,'font_result':severity(values or ['unknown']),'actual_pdf_fonts':dp['actual_fonts'],'actual_pdf_characters':dp['characters'],'source_explicit_run_statistics':sp['explicit_run_font_statistics'],'bullet_declarations':sp['bullet_declarations'],'unresolved_source_objects':sp['unresolved_objects'],'shape_checks':shape_results,'unassigned_pdf_characters':unassigned,'findings':findings})
    return {'tool_version':VERSION,'execution_status':'completed','font_result':severity([p['font_result'] for p in pages]),'checked_at':datetime.datetime.now().astimezone().isoformat(),'inputs':{'pptx':str(pptx_path.resolve()),'pdf':str(pdf_path.resolve()),'pptx_sha256':sha(pptx_path),'pdf_sha256':sha(pdf_path),'aliases_sha256':sha(aliases_path) if aliases_path else None},'source_page_count':len(source),'pdf_page_count':len(pdf),'alias_evidence':alias_entries,'pages':pages,'limits':['verified仅指本PDF中可提取且可定位的非空白字符字体名/字重，与已明确声明并已核别名的PPT文字一致','不证明可见字形无缺字或乱码，不证明收件人机器/PPT或WPS打开不会替代；图片里的文字不在可核字符范围', '合成粗体、斜体等PDF绘制效果未解析，face字重差异不直接等于人眼看到不粗，应结合源值与预览核对','不把fc-match视为PDF实际用字证据；别名必须由提供者核实，不能把不同字体合并为同一家族','主题/继承/未明确东亚字体/复杂文字/旋转或组合变换/图表表格/符号编码未解析则unknown','PDF文本转轮廓、整页图片、不可解码字符不作为verified；几何和文字配准不能代替人眼检查','这不是原生PowerPoint/WPS交互播放验收，也不是客户确认']}

def report_markdown(result):
    s=['# 实际PDF字体核验（候选工具）',f'结果：**{result["font_result"]}**。执行已完成；unknown需要人工核对，mismatch表示在可对应字符上存在字体家族或字重差异。','\n只核对这一份实际PDF，不延伸为收件人机器的保证。','\n|页|结果|PDF实际字体|尚待核对|','|---|---|---|---|']
    for p in result['pages']:
        fonts='、'.join(f['normalized_name'] for f in p.get('actual_pdf_fonts',[])) or '无可提取字体';issues='；'.join(x['reason'] for x in p.get('findings',[]))
        reason_counts=Counter(reason for sh in p.get('shape_checks',[]) for c in sh.get('character_comparisons',[]) for reason in c['reasons'])
        issues+='；'+'；'.join(f'{k}({v})' for k,v in reason_counts.items()) if reason_counts else ''
        s.append(f'|{p["page"]}|{p["font_result"]}|{fonts}|{issues or p.get("reason","可核范围内一致")}|')
    s+=['\n## 怎样用这个结果','\n- verified：此PDF可核范围内字体名与已明确源值一致，仍需看预览和目标软件。','- mismatch：定位JSON里的character_comparisons，看实际字符、源字体和PDF字体；修字体或核别名后另存重渲染。','- unknown：先补明确字体/东亚覆盖或核符号、主题与配准；不能把未知当作无替代。','\n## 边界']
    s+=['\n- '+v for v in result['limits']]
    return '\n'.join(s)+'\n'

def main():
    ap=argparse.ArgumentParser(description=__doc__);ap.add_argument('--pptx',required=True,type=Path);ap.add_argument('--pdf',required=True,type=Path);ap.add_argument('--aliases',type=Path);ap.add_argument('--output-dir',required=True,type=Path);a=ap.parse_args()
    if a.output_dir.exists():ap.error('输出目录已存在，拒绝覆盖；请另选新目录')
    if not a.output_dir.parent.is_dir():ap.error('输出父目录须已存在')
    result=check_fonts(a.pptx,a.pdf,a.aliases);a.output_dir.mkdir();(a.output_dir/'字体核验.json').write_text(json.dumps(result,ensure_ascii=False,indent=2));(a.output_dir/'字体核验报告.md').write_text(report_markdown(result));print(json.dumps({'execution_status':'completed','font_result':result['font_result'],'output':str(a.output_dir)},ensure_ascii=False))
    # Completion is not a pass. Consumers must examine font_result, not just exit 0.
if __name__=='__main__':main()
