#!/usr/bin/env python3
"""Render PPTX via existing LibreOffice, then generate page PNGs and contact sheets."""
import argparse,json,os,shutil,subprocess
from pathlib import Path
import xml.etree.ElementTree as ET

def find_soffice(explicit):
    if explicit:
        path=Path(explicit).expanduser().resolve()
        if path.is_file():return str(path)
        raise FileNotFoundError('指定LibreOffice程序不存在')
    found=shutil.which('soffice')
    if found:return found
    cached=Path.home()/'.cache/codex-runtimes/codex-primary-runtime/dependencies/native/libreoffice-headless/libreoffice/LibreOfficeDev.app/Contents/MacOS/soffice'
    if cached.is_file():return str(cached)
    raise FileNotFoundError('未找到LibreOffice；使用--soffice指定现有程序，预览尚未完成')

def render(pptx,outdir,soffice=None,font_dirs=None):
    import pypdfium2 as pdfium
    from PIL import Image,ImageDraw,ImageFont
    if outdir.exists():raise FileExistsError('预览目录已存在，禁止覆盖')
    if not pptx.is_file():raise FileNotFoundError('PPTX不存在')
    executable=find_soffice(soffice)
    outdir.mkdir(parents=True);outdir=outdir.resolve();pptx=pptx.resolve()
    dirs=[Path(p).expanduser() for p in font_dirs or []]
    dirs += [Path('/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts'),Path('/System/Library/Fonts'),Path('/System/Library/Fonts/Supplemental'),Path('/usr/share/fonts'),Path('/usr/local/share/fonts'),Path.home()/'.local/share/fonts',Path.home()/'.fonts']
    dirs=list(dict.fromkeys(p.resolve() for p in dirs if p.is_dir()))
    env=os.environ.copy()
    if dirs:
        tree=ET.Element('fontconfig')
        for directory in dirs:ET.SubElement(tree,'dir').text=str(directory)
        ET.SubElement(tree,'cachedir').text=str(outdir/'.font-cache')
        config=outdir/'fontconfig.xml'
        config.write_text('<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd">'+ET.tostring(tree,encoding='unicode'))
        env['FONTCONFIG_FILE']=str(config)
    profile=(outdir/'.lo-profile').as_uri()
    result=subprocess.run([executable,'-env:UserInstallation='+profile,'--headless','--convert-to','pdf','--outdir',str(outdir),str(pptx)],env=env,capture_output=True,text=True,timeout=120)
    pdf=outdir/(pptx.stem+'.pdf')
    if result.returncode or not pdf.is_file():raise RuntimeError('PDF导出失败：'+result.stdout[-600:]+result.stderr[-600:])
    document=pdfium.PdfDocument(str(pdf));images=[];pagepaths=[]
    for i in range(len(document)):
        page=document[i];im=page.render(scale=1600/page.get_width()).to_pil().convert('RGB')
        target=outdir/f'page-{i+1:02d}.png';im.save(target);pagepaths.append(str(target));images.append(im)
    if not images:raise RuntimeError('PDF没有可渲染页面')
    overview=[]
    for start in range(0,len(images),12):
        batch=images[start:start+12];thumb_h=round(batch[0].height*800/batch[0].width)
        canvas=Image.new('RGB',(1600,((len(batch)+1)//2)*(thumb_h+36)),'#eeeeee');draw=ImageDraw.Draw(canvas)
        for j,im in enumerate(batch):
            x=(j%2)*800;y=(j//2)*(thumb_h+36)
            draw.text((x+15,y+8),f'Page {start+j+1}',fill='#333333')
            canvas.paste(im.resize((800,thumb_h)),(x,y+36))
        target=outdir/f'overview-{start//12+1:02d}.png';canvas.save(target);overview.append(str(target))
    record={'pptx':str(pptx),'pdf':str(pdf),'page_count':len(document),'page_pngs':pagepaths,'overview_pngs':overview,'renderer':executable,'font_directories':[str(p) for p in dirs],'visual_inspection':'required','limits':['导出成功不等于字形或布局正确','实际PowerPoint编辑播放仍需对应应用检查']}
    (outdir/'render-record.json').write_text(json.dumps(record,ensure_ascii=False,indent=2))
    return record

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--pptx',type=Path,required=True);p.add_argument('--outdir',type=Path,required=True);p.add_argument('--soffice');p.add_argument('--font-dir',action='append',default=[])
    a=p.parse_args()
    try:
        r=render(a.pptx,a.outdir,a.soffice,a.font_dir)
        print(json.dumps({'page_count':r['page_count'],'pdf':r['pdf'],'overview':r['overview_pngs'],'visual_check':'required'},ensure_ascii=False));return 0
    except (OSError,RuntimeError,ImportError,subprocess.TimeoutExpired) as e:p.exit(2,str(e)+'\n')

if __name__=='__main__':raise SystemExit(main())
