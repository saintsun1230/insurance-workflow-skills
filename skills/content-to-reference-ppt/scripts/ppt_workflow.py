#!/usr/bin/env python3
"""Inspect -> preflight -> build -> attach actual review. Never auto-approve visuals."""
from pathlib import Path
import argparse,ctypes,datetime,hashlib,io,json,os,re,shutil,sys,tempfile,uuid
from zipfile import ZipFile
from xml.etree import ElementTree as ET
sys.path.insert(0,str(Path(__file__).parent/'lib'))
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from assemble_reference import assemble,parse_pages,load,Assembler,validate_package
from replace_text_preserve_style import replace,shapes_by_path
from check_frozen_layout import check,without_text,SLIDE
from render_preview import render,find_soffice

def sha(blob):return hashlib.sha256(blob).hexdigest()
def strict_int(value):return type(value) is int and value>=0
def jwrite(path,data):
 with Path(path).open('x',encoding='utf-8') as f:json.dump(data,f,ensure_ascii=False,indent=2)
def fsha(path):return sha(Path(path).read_bytes())
def notes(sl):return sl.notes_slide.notes_text_frame.text if sl.has_notes_slide else ''
def text_control(value):return any(ord(c)<32 and c not in '\t' for c in value)
def raw_text(sl):
 rows=[]
 for _,s in shapes_by_path(sl.shapes).items():
  if s.has_text_frame:rows.append(s.text)
  if s.has_table:rows.extend(c.text for row in s.table.rows for c in row.cells)
 return '\n'.join(rows)
def occlusion_candidates(sl):
 warnings=[];top=list(sl.shapes)
 for path,shape in shapes_by_path(sl.shapes).items():
  if not shape.has_text_frame or not shape.text.strip():continue
  area=shape.width*shape.height
  if area<=0:continue
  for index,picture in enumerate(top):
   if index<=path[0] or picture.shape_type!=MSO_SHAPE_TYPE.PICTURE:continue
   w=max(0,min(shape.left+shape.width,picture.left+picture.width)-max(shape.left,picture.left))
   h=max(0,min(shape.top+shape.height,picture.top+picture.height)-max(shape.top,picture.top))
   ratio=w*h/area
   if ratio>=.8:
    warnings.append({'shape_path':list(path),'shape_id':shape.shape_id,'later_picture_shape_path':[index],'later_picture_shape_id':picture.shape_id,'estimated_overlap_ratio':round(ratio,4),'status':'possible_text_occlusion','limit':'矩形/绘制顺序初筛；透明度和组变换未精确求解，必须看实际图'})
 return warnings

def font_record(run):
 f=run.font
 return {'name':f.name,'pt':f.size.pt if f.size is not None else None,'bold':f.bold,'italic':f.italic,'inherited_fields_may_be_null':True}
def inspect(source,pages):
 source=Path(source).resolve();p=Presentation(source)
 if not pages:pages=list(range(1,len(p.slides)+1))
 if any(type(n) is not int or not 1<=n<=len(p.slides) for n in pages):raise ValueError('页号超范围')
 out=[]
 for n in pages:
  sl=p.slides[n-1];items=[]
  for path,s in shapes_by_path(sl.shapes).items():
   rec={'shape_path':list(path),'shape_id':s.shape_id,'type':str(s.shape_type),'name':s.name,'bounds_emu':[s.left,s.top,s.width,s.height],'editable_by_this_tool':bool(s.has_text_frame),'text_runs':[]}
   if s.has_text_frame:
    rec['full_text']=s.text
    for pi,par in enumerate(s.text_frame.paragraphs):
     for ri,run in enumerate(par.runs):rec['text_runs'].append({'paragraph':pi,'run':ri,'expected':run.text,'font':font_record(run)})
   if s.has_table:rec['table_cells']=[[c.text for c in row.cells] for row in s.table.rows];rec['editable_by_this_tool']=False
   if s.has_chart:rec['editable_by_this_tool']=False;rec['chart_data_edit_supported']=False
   if s.shape_type==MSO_SHAPE_TYPE.PICTURE:
    rec['picture_text_not_OCRed']=True
    rec['possibly_full_page_picture']=bool(s.width>=p.slide_width*.95 and s.height>=p.slide_height*.95 and s.left<=p.slide_width*.05 and s.top<=p.slide_height*.05)
   items.append(rec)
  out.append({'source_page':n,'notes_exists':sl.has_notes_slide,'notes_text':notes(sl),'shapes':items,'visibility_warnings':occlusion_candidates(sl)})
 return {'source':str(source),'source_sha256':fsha(source),'source_page_count':len(p.slides),'page_size_emu':[p.slide_width,p.slide_height],'pages':out,'visibility_limits':['读取到文字不证明实际可见；文字可能被图片或其他对象覆盖','图片没有OCR；整页图片判断仅依据几何范围，不能还原图中文字','shape_path/paragraph/run均零起始；shape_id保留源值，需与路径一起校验','表格/图表/图片可保留但本入口不能改其数据；必须实际看参考画面']}

def load_plan(path):
 path=Path(path).resolve()
 if path.stat().st_size>10_000_000:raise ValueError('计划超过10MB保护边界')
 data=json.loads(path.read_text(encoding='utf-8'))
 if not isinstance(data,dict):raise ValueError('计划必须是JSON对象')
 if set(data)-{'version','label','source','slides'}:raise ValueError('计划含未知字段')
 if data.get('version')!=1 or type(data.get('version')) is not int:raise ValueError('version必须为整数1')
 src=data.get('source')
 if not isinstance(src,dict) or set(src)!={'path','sha256'} or not isinstance(src['path'],str):raise ValueError('source须明确path和sha256')
 source=(path.parent/src['path']).resolve()
 if not isinstance(src['sha256'],str) or not re.fullmatch('[0-9a-f]{64}',src['sha256']):raise ValueError('source.sha256须为64位小写SHA256')
 if fsha(source)!=src['sha256']:raise ValueError('源SHA256不符；请重新inspect真实版本，不自动更新哈希')
 return path,data,source

def preflight(path):
 path,data,source=load_plan(path);prs=Presentation(source);slides=data.get('slides')
 if not isinstance(slides,list) or not 1<=len(slides)<=200:raise ValueError('slides须有1至200项')
 pages=[];reports=[]
 for output_page,item in enumerate(slides,1):
  if not isinstance(item,dict) or set(item)-{'source_page','purpose','edits','notes','visible_required_terms','notes_required_terms'}:raise ValueError(f'第{output_page}页字段不合法')
  n=item.get('source_page')
  if type(n) is not int or not 1<=n<=len(prs.slides):raise ValueError(f'第{output_page}页source_page超范围')
  sl=prs.slides[n-1];shapes=shapes_by_path(sl.shapes);edits=item.get('edits',[]);used=set();changes={}
  if not isinstance(edits,list):raise ValueError('edits必须为数组')
  for e in edits:
   if not isinstance(e,dict) or set(e)!={'shape_path','shape_id','paragraph','run','expected','text'}:raise ValueError('每个edit须明确shape_path,shape_id,paragraph,run,expected,text')
   sp=e['shape_path']
   if not isinstance(sp,list) or not sp or not all(strict_int(x) for x in sp):raise ValueError('shape_path须为非负整数索引路径')
   key=(tuple(sp),e['paragraph'],e['run'])
   if not strict_int(e['paragraph']) or not strict_int(e['run']) or type(e['shape_id']) is not int:raise ValueError('对象或段落/片段索引须为整数')
   if key in used:raise ValueError('同一页同一文字片段重复编辑')
   used.add(key)
   if tuple(sp) not in shapes:raise ValueError('shape_path不存在；重新inspect')
   s=shapes[tuple(sp)]
   if s.shape_id!=e['shape_id']:raise ValueError('shape_path与shape_id不一致')
   if not s.has_text_frame or s.has_table or s.has_chart:raise ValueError('本入口只改文本框/组内形状的run，不支持表格/图表/图片编辑')
   try:run=s.text_frame.paragraphs[e['paragraph']].runs[e['run']]
   except IndexError:raise ValueError('段落/run索引不存在')
   if not isinstance(e['expected'],str) or run.text!=e['expected']:raise ValueError(f'输出第{output_page}页旧句不匹配：实际为{run.text!r}；请按inspect填写')
   if not isinstance(e['text'],str) or text_control(e['text']):raise ValueError('新run只能是字符串，不得换行/带控制字符；结构变更另做')
   changes[key]=e['text']
  predicted=[]
  for sp,s in shapes.items():
   if s.has_text_frame:
    predicted.append('\n'.join(''.join(changes.get((sp,pi,ri),run.text) for ri,run in enumerate(par.runs)) for pi,par in enumerate(s.text_frame.paragraphs)))
   if s.has_table:predicted.extend(c.text for row in s.table.rows for c in row.cells)
  predicted='\n'.join(predicted)
  terms=item.get('visible_required_terms')
  if not isinstance(terms,list) or any(not isinstance(t,str) or not t for t in terms):raise ValueError('每页须显式提供visible_required_terms字符串数组')
  missing=[t for t in terms if t not in predicted]
  if missing:raise ValueError(f'输出第{output_page}页原生文本不含必要片段：{missing}')
  newnotes=item.get('notes',notes(sl))
  if not isinstance(newnotes,str):raise ValueError('notes必须为完整字符串；省略则保留原备注')
  nterms=item.get('notes_required_terms',[])
  if not isinstance(nterms,list) or any(not isinstance(t,str) or not t for t in nterms):raise ValueError('notes_required_terms必须为非空字符串数组或空数组')
  if any(t not in newnotes for t in nterms):raise ValueError('备注缺少必要片段')
  visibility=[w for w in occlusion_candidates(sl) if any(e['shape_path']==w['shape_path'] for e in edits)]
  pages.append(n);reports.append({'visibility_warnings':visibility,'output_page':output_page,'source_page':n,'run_edits':len(edits),'required_terms_in_native_text':True,'visibility_or_semantics_approved':False,'notes_will_be_initialized':not sl.has_notes_slide and 'notes' in item})
 _,raw=load(source);built=Assembler(raw,pages).build();validate_package(built)
 return {'program_preflight':'pass','source':str(source),'source_sha256':data['source']['sha256'],'plan_sha256':fsha(path),'output_page_count':len(pages),'pages':reports,'limits':['necessary terms are substring checks in native XML, not visual or semantic validation','source picture text is not extracted; hidden text is not filtered','no target directory or PPT created by validate']},data,source

def full_freeze(baseline,candidate):
 report=check(baseline,candidate);issues=list(report['issues'])
 with ZipFile(baseline) as a,ZipFile(candidate) as b:
  na=set(a.namelist());nb=set(b.namelist())
  if na!=nb:issues.append({'type':'package_parts_changed'})
  for n in sorted(na&nb):
   if SLIDE.fullmatch(n):continue
   if re.fullmatch(r'ppt/notesSlides/notesSlide\d+\.xml',n):continue
   if a.read(n)!=b.read(n):issues.append({'type':'non_text_or_non_notes_part_changed','part':n})
 report['issues']=issues;report['status']='fail' if issues else 'pass';report['scope']='全部非页文字、非notes正文部件逐字节一致，包括chart/xlsx与关系'
 return report

def initialize_notes(assembled,baseline,items):
 prs=Presentation(assembled);initialized=[]
 for i,item in enumerate(items):
  if 'notes' in item and not prs.slides[i].has_notes_slide:
   prs.slides[i].notes_slide
   initialized.append(i+1)
 one=io.BytesIO();prs.save(one);p=Presentation(io.BytesIO(one.getvalue()));two=io.BytesIO();p.save(two)
 with ZipFile(io.BytesIO(one.getvalue())) as a,ZipFile(io.BytesIO(two.getvalue())) as b:
  if set(a.namelist())!=set(b.namelist()) or any(a.read(n)!=b.read(n) for n in a.namelist()):raise ValueError('备注初始化后两次保存不稳定')
 with ZipFile(assembled) as a,ZipFile(io.BytesIO(two.getvalue())) as b:
  for n in a.namelist():
   if SLIDE.fullmatch(n) and a.read(n)!=b.read(n):raise ValueError('备注初始化改变可见页XML')
 with baseline.open('xb') as f:f.write(two.getvalue())
 return {'initialized_output_pages':initialized,'visible_slide_xml_unchanged':True,'two_save_stability':'pass','reason':'先显式初始化需要的备注部件，再把此版本作为冻结基线；没有修改版式'}

def publish_dir(src,dst):
 if os.path.lexists(dst):raise FileExistsError('目标路径已存在（含软链接），禁止覆盖或跟随')
 if sys.platform=='darwin':
  lib=ctypes.CDLL(None,use_errno=True);fn=lib.renamex_np;fn.argtypes=[ctypes.c_char_p,ctypes.c_char_p,ctypes.c_uint];fn.restype=ctypes.c_int;rc=fn(os.fsencode(src),os.fsencode(dst),4)
 elif sys.platform.startswith('linux'):
  lib=ctypes.CDLL(None,use_errno=True)
  if not hasattr(lib,'renameat2'):raise OSError('系统缺少exclusive目录发布接口；不降级覆盖')
  fn=lib.renameat2;fn.argtypes=[ctypes.c_int,ctypes.c_char_p,ctypes.c_int,ctypes.c_char_p,ctypes.c_uint];fn.restype=ctypes.c_int;rc=fn(-100,os.fsencode(src),-100,os.fsencode(dst),1)
 elif os.name=='nt':os.rename(src,dst);return
 else:raise OSError('本平台尚未实现exclusive目录发布；不降级覆盖')
 if rc:err=ctypes.get_errno();raise OSError(err,os.strerror(err),str(dst))

def build(plan,output,soffice=None,font_dirs=None):
 output=Path(output).expanduser()
 # Resolve legitimate parent links, but never follow an existing output leaf.
 if os.path.lexists(output):raise FileExistsError('目标路径已存在（含软链接），禁止覆盖或跟随')
 output=output.parent.resolve()/output.name
 if os.path.lexists(output):raise FileExistsError('目标路径已存在（含软链接），禁止覆盖或跟随')
 if not output.parent.is_dir():raise FileNotFoundError('输出父目录不存在')
 phase='preflight';pre,data,source=preflight(plan)
 executable=find_soffice(soffice)
 import pypdfium2,PIL
 phase='assemble';published=False
 try:
  with tempfile.TemporaryDirectory(prefix='.ppt-workflow-',dir=output.parent) as tmp:
   temp=Path(tmp);payload=temp/'payload';payload.mkdir();work=temp/'work';work.mkdir()
   mapping=assemble(source,[i['source_page'] for i in data['slides']],work/'assembled.pptx')
   if mapping['source_sha256']!=data['source']['sha256']:raise ValueError('source changed after preflight')
   init=initialize_notes(work/'assembled.pptx',payload/'baseline.pptx',data['slides'])
   edits={'baseline_sha256':fsha(payload/'baseline.pptx'),'slides':[dict({'page':i+1,'edits':item.get('edits',[])},**({'notes':item['notes']} if 'notes' in item else {})) for i,item in enumerate(data['slides'])]}
   phase='strict_edit';result=replace(payload/'baseline.pptx',edits,payload/'editable.pptx');freeze=full_freeze(payload/'baseline.pptx',payload/'editable.pptx')
   if freeze['status']!='pass':raise ValueError('非文字或非备注部件改变：'+json.dumps(freeze['issues'],ensure_ascii=False))
   p=Presentation(payload/'editable.pptx');note_records=[]
   for i,item in enumerate(data['slides']):
    sl=p.slides[i];missing=[t for t in item['visible_required_terms'] if t not in raw_text(sl)]
    if missing:raise ValueError('保存后缺必要片段：'+str(missing))
    if 'notes' in item and notes(sl)!=item['notes']:raise ValueError('保存后备注与计划不一致')
    note_records.append({'page':i+1,'notes':notes(sl)})
   jwrite(payload/'notes.json',note_records)
   (payload/'notes.md').write_text('\n\n'.join('## 第'+str(x['page'])+'页\n\n'+x['notes'] for x in note_records),encoding='utf-8')
   phase='render';render_records=[]
   for stem in ['baseline','editable']:
    record=render(payload/(stem+'.pptx'),work/(stem+'-render'),executable,font_dirs)
    if record['page_count']!=len(data['slides']):raise ValueError('实际渲染页数不符')
    d=payload/('baseline-preview' if stem=='baseline' else 'preview');d.mkdir()
    shutil.copy2(record['pdf'],d/(stem+'.pdf'))
    for image in record['page_pngs']+record['overview_pngs']:shutil.copy2(image,d/Path(image).name)
    render_records.append({'artifact':stem,'page_count':record['page_count'],'renderer':record['renderer'],'font_directories':record['font_directories'],'visual_inspection':'pending','PDF':str((d/(stem+'.pdf')).relative_to(payload))})
   phase='report'
   from PIL import Image,ImageChops
   visible_change=[];blocking=[]
   for i,item in enumerate(data['slides'],1):
    a=Image.open(payload/'baseline-preview'/f'page-{i:02d}.png').convert('RGB');b=Image.open(payload/'preview'/f'page-{i:02d}.png').convert('RGB')
    equal=a.size==b.size and ImageChops.difference(a,b).getbbox() is None
    effective=sum(e['expected']!=e['text'] for e in item.get('edits',[]))
    visible_change.append({'page':i,'effective_text_edits':effective,'baseline_final_pixels_identical':equal})
    if effective and equal:blocking.append({'page':i,'reason':'原生文字已经改动，但实际渲染与基线逐像素相同；可能被覆盖，不能标审图完成'})
   jwrite(payload/'rendered-change-check.json',{'pages':visible_change,'blocking_visual_observations':blocking,'limit':'有像素变化也不证明改到了正确可见位置'})
   # Keep source mapping and complete machine-written edit plan for reproducibility.
   jwrite(payload/'input-plan.json',data);jwrite(payload/'normalized-edit-plan.json',edits)
   mapping['output']='baseline.pptx';mapping['output_sha256']=fsha(payload/'baseline.pptx');mapping['notes_initialization']=init
   jwrite(payload/'source-mapping.json',mapping);jwrite(payload/'preflight.json',pre)
   freeze['baseline']='baseline.pptx';freeze['candidate']='editable.pptx';jwrite(payload/'frozen-layout.json',freeze)
   jwrite(payload/'render-record.json',render_records)
   report={'schema_version':1,'program_checks':'pass','actual_visual_review':'pending','semantic_approval':'not asserted','native_GUI_edit_playback':'not tested','source_sha256':data['source']['sha256'],'editable_sha256':fsha(payload/'editable.pptx'),'page_count':len(data['slides']),'source_unchanged':fsha(source)==data['source']['sha256'],'visibility_warnings':[{"page":r['output_page'],"warnings":r['visibility_warnings']} for r in pre['pages'] if r['visibility_warnings']],'blocking_visual_observations':blocking,'review_input_required':['artifact_manifest_sha256','reviewer_type','reviewer_name','method','pages with facts/overflow/fonts/style and observations'],'limits':['substring presence is not semantic or visibility approval','frozen XML does not prove text fits','render success does not prove correct font or visual match','no zip or external publication is performed']}
   if not report['source_unchanged']:raise ValueError('source changed during build')
   jwrite(payload/'program-report.json',report)
   manifest={'page_count':len(data['slides']),'files':[{'path':str(f.relative_to(payload)),'sha256':fsha(f),'bytes':f.stat().st_size} for f in sorted(payload.rglob('*')) if f.is_file()]}
   jwrite(payload/'artifact-manifest.json',manifest)
   phase='publish';publish_dir(payload,output);published=True
  return {'output':str(output),'program_checks':'pass','actual_visual_review':'pending','manifest_sha256':fsha(output/'artifact-manifest.json'),'PPTX':str(output/'editable.pptx')}
 except Exception as exc:
  if published:
   verify_manifest(output)
   return {'output':str(output),'program_checks':'pass','actual_visual_review':'pending','manifest_sha256':fsha(output/'artifact-manifest.json'),'warning':'完整输出已发布；临时工作区清理异常：'+str(exc)}
  failure=output.parent/(output.name+'.failure.'+uuid.uuid4().hex[:10]+'.json')
  jwrite(failure,{'phase':phase,'reason':str(exc),'target_exists':output.exists(),'no_success_claim':True,'plan':str(Path(plan).resolve())})
  raise RuntimeError('制作未完成；'+str(exc)+'；故障记录：'+str(failure)) from exc

def verify_manifest(delivery):
 delivery=Path(delivery).resolve();m=delivery/'artifact-manifest.json';data=json.loads(m.read_text())
 for row in data['files']:
  f=(delivery/row['path']).resolve()
  if not f.is_relative_to(delivery) or not f.is_file() or fsha(f)!=row['sha256']:raise ValueError('成品文件发生变化或缺失，拒绝附审图记录：'+row['path'])
 return data,fsha(m)
def attach_review(delivery,review):
 delivery=Path(delivery).resolve();manifest,msha=verify_manifest(delivery);r=json.loads(Path(review).read_text(encoding='utf-8'))
 if r.get('artifact_manifest_sha256')!=msha:raise ValueError('审图记录绑定的成品清单SHA不符')
 if r.get('reviewer_type') not in ['AI','human','not_done']:raise ValueError('审图者类型须AI、human或not_done')
 if not isinstance(r.get('reviewer_name'),str) or not isinstance(r.get('method'),str):raise ValueError('须记录审图者与真实检查方法')
 rows=r.get('pages');count=manifest['page_count']
 if not isinstance(rows,list) or len(rows)!=count or sorted(x.get('page',0) for x in rows)!=list(range(1,count+1)):raise ValueError('每页须有且仅有一项审图结论')
 for row in rows:
  if type(row.get('page')) is not int:raise ValueError('页号须整数')
  for k in ['facts','overflow','fonts','style']:
   if row.get(k) not in ['pass','fail','unverified']:raise ValueError('每页事实/溢出/字体/样式须pass、fail或unverified')
  if not isinstance(row.get('observations'),str) or not row['observations'].strip():raise ValueError('每页须写真实观察，不自动生成通过结论')
  if row.get('evidence_image')!=f"preview/page-{row['page']:02d}.png":raise ValueError('每页须指向当前实际PNG')
 if r['reviewer_type']=='not_done' and any(x[k]!='unverified' for x in rows for k in ['facts','overflow','fonts','style']):raise ValueError('未做审图不能填通过结论')
 overall='fail' if any(x[k]=='fail' for x in rows for k in ['facts','overflow','fonts','style']) else ('reviewed' if r['reviewer_type']!='not_done' and all(x[k]=='pass' for x in rows for k in ['facts','overflow','fonts','style']) else 'pending')
 program=json.loads((delivery/'program-report.json').read_text())
 if overall=='reviewed' and program.get('blocking_visual_observations'):raise ValueError('存在改字但渲染不变的可见性卡点，不能附全通过审图记录；请定位遮挡并另存修正版本')
 record=dict(r,overall=overall,manifest_verified=True,recorded_at=datetime.datetime.now(datetime.timezone.utc).isoformat())
 target=delivery/('actual-review-'+uuid.uuid4().hex[:10]+'.json');jwrite(target,record)
 return {'review_record':str(target),'actual_visual_review':overall,'program_report_remains_original_pending_record':True,'external_publication':False}

def main():
 p=argparse.ArgumentParser(description=__doc__);sub=p.add_subparsers(dest='command',required=True)
 i=sub.add_parser('inspect');i.add_argument('--source',required=True,type=Path);i.add_argument('--pages',type=parse_pages);i.add_argument('--output',type=Path)
 v=sub.add_parser('validate');v.add_argument('--plan',required=True,type=Path)
 b=sub.add_parser('build');b.add_argument('--plan',required=True,type=Path);b.add_argument('--output',required=True,type=Path);b.add_argument('--soffice');b.add_argument('--font-dir',action='append',default=[])
 a=sub.add_parser('attach-review');a.add_argument('--delivery',required=True,type=Path);a.add_argument('--review',required=True,type=Path)
 args=p.parse_args()
 try:
  if args.command=='inspect':
   result=inspect(args.source,args.pages)
   if args.output:jwrite(args.output,result)
  elif args.command=='validate':result=preflight(args.plan)[0]
  elif args.command=='build':result=build(args.plan,args.output,args.soffice,args.font_dir)
  else:result=attach_review(args.delivery,args.review)
  print(json.dumps(result,ensure_ascii=False,indent=2));return 0
 except Exception as e:p.exit(2,str(e)+'\n')
if __name__=='__main__':raise SystemExit(main())
