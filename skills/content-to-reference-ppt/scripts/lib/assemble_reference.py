#!/usr/bin/env python3
"""Create a stable PPTX baseline by selecting/repeating/reordering ONE reference.

Scope: static native text, groups, tables, embedded images and standard embedded
charts. The source is read-only. Complex or unknown relationships are refused.
Requires: python-pptx and lxml. Does not render or establish client approval.
"""
import argparse
from copy import deepcopy
import hashlib
import io
import json
import os
import posixpath
from pathlib import Path
import re
import tempfile
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile, ZIP_DEFLATED, BadZipFile

from lxml import etree as ET
from pptx import Presentation

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
XMLP = ET.XMLParser(resolve_entities=False, no_network=True)
SHARED = {'slideLayout', 'slideMaster', 'notesMaster', 'handoutMaster',
          'theme', 'themeOverride', 'image', 'hdphoto', 'tableStyles',
          'printerSettings', 'presProps', 'viewProps', 'thumbnail',
          'core-properties', 'extended-properties', 'custom-properties',
          'commentAuthors', 'chartStyle', 'chartColorStyle'}
MUTABLE = {'notesSlide', 'chart', 'package', 'tags'}
REJECT_TAGS = {'custShowLst', 'sectionLst', 'oleObj', 'control', 'contentPart'}


class Unsupported(ValueError):
    pass


def digest(data):
    return hashlib.sha256(data).hexdigest()


def xml(data):
    return ET.fromstring(data, parser=XMLP)


def dumped(node):
    return ET.tostring(node, encoding='UTF-8', xml_declaration=True, standalone=True)


def rel_path(part):
    return posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels') if part else '_rels/.rels'


def target(part, value):
    parsed = urlsplit(value)
    if parsed.scheme or parsed.netloc or parsed.query or parsed.fragment:
        raise Unsupported(f'不支持带协议、查询或片段的内部关系：{part} -> {value}')
    v = unquote(parsed.path)
    name = posixpath.normpath(v.lstrip('/') if v.startswith('/') else posixpath.join(posixpath.dirname(part), v))
    if name.startswith('../') or name in {'.', '..'} or '\\' in name:
        raise Unsupported('包内关系越界或路径不规范：' + value)
    return name


def relative(owner, dest):
    return posixpath.relpath(dest, posixpath.dirname(owner) or '.')


def load(source):
    raw = source.read_bytes()
    with ZipFile(io.BytesIO(raw)) as z:
        infos = z.infolist()
        names = [x.filename for x in infos if not x.is_dir()]
        if len(names) != len(set(names)):
            raise Unsupported('ZIP中存在同名部件，拒绝歧义输入')
        if sum(i.file_size for i in infos) > 512 * 1024 * 1024:
            raise Unsupported('展开包超过512MB；本补充工具未验证此规模')
        if any(n.startswith('/') or '..' in n.split('/') or '\\' in n for n in names):
            raise Unsupported('ZIP部件路径不规范')
        data = {n: z.read(n) for n in names}
    if any('vbaProject' in n or n.startswith('_xmlsignatures/') for n in data):
        raise Unsupported('宏或数字签名课件不在支持范围内')
    return raw, data


class Assembler:
    def __init__(self, data, pages):
        self.data, self.out, self.ctypes = data, {}, {}
        self.counters, self.shared_done = {}, set()
        types = xml(data['[Content_Types].xml'])
        self.defaults = {e.get('Extension'): e.get('ContentType') for e in types if ET.QName(e).localname == 'Default'}
        self.overrides = {e.get('PartName').lstrip('/'): e.get('ContentType') for e in types if ET.QName(e).localname == 'Override'}
        rootrels = self.rels('')
        main = [r for r in rootrels if self.kind(r) == 'officeDocument']
        if len(main) != 1 or main[0].get('TargetMode') == 'External':
            raise Unsupported('未找到唯一的内部演示文稿入口')
        self.pres = target('', main[0].get('Target'))
        self.pres_xml = xml(data[self.pres])
        if self.pres_xml.tag != f'{{{P}}}presentation':
            raise Unsupported('仅支持普通PPTX演示文稿，非Strict OOXML或其他格式')
        self.check_xml(self.pres, self.pres_xml)
        self.pres_rels = self.rels(self.pres)
        relmap = {r.get('Id'): r for r in self.pres_rels}
        lst = self.pres_xml.find(f'{{{P}}}sldIdLst')
        if lst is None:
            raise Unsupported('课件没有幻灯片列表')
        self.original_ids = list(lst)
        self.slides = [target(self.pres, relmap[e.get(f'{{{R}}}id')].get('Target')) for e in lst]
        if not pages or len(pages) > 200 or any(type(x) is not int or x < 1 or x > len(self.slides) for x in pages):
            raise ValueError(f'页号须为1至{len(self.slides)}的整数；页号列表须有1至200项')
        self.pages = pages
        self.layouts, self.masters = set(), set()
        for i in pages:
            slide = self.slides[i-1]
            rels = [r for r in self.rels(slide) if self.kind(r) == 'slideLayout']
            if len(rels) != 1:
                raise Unsupported('每个选中页必须关联唯一版式：' + slide)
            layout = target(slide, rels[0].get('Target')); self.layouts.add(layout)
            masters = [r for r in self.rels(layout) if self.kind(r) == 'slideMaster']
            if len(masters) != 1:
                raise Unsupported('版式必须关联唯一母版：' + layout)
            self.masters.add(target(layout, masters[0].get('Target')))
        self.mapping = []

    @staticmethod
    def kind(rel):
        uri = rel.get('Type', '')
        name = uri.rsplit('/', 1)[-1]
        known = (uri.startswith(R + '/') or
                 uri in {PKG+'/metadata/core-properties', PKG+'/metadata/thumbnail',
                         'http://schemas.microsoft.com/office/2007/relationships/hdphoto',
                         'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
                         'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle'})
        if not known:
            raise Unsupported('未识别的关系命名空间：' + uri)
        return name

    def rels(self, part):
        name = rel_path(part)
        return list(xml(self.data[name])) if name in self.data else []

    def content_type(self, part):
        typ = self.overrides.get(part) or self.defaults.get(part.rsplit('.', 1)[-1])
        if not typ:
            raise Unsupported('部件缺内容类型：' + part)
        return typ

    def put(self, src, dest, blob):
        if dest in self.out:
            raise RuntimeError('输出部件发生碰撞：' + dest)
        self.out[dest] = blob
        self.ctypes[dest] = self.content_type(src)

    def check_xml(self, part, node):
        for e in node.iter():
            name = ET.QName(e).localname
            if name in REJECT_TAGS:
                raise Unsupported(f'检测到不支持的复杂结构 {name}：{part}')
            if name == 'timing':
                raise Unsupported('含对象动画时间线，本版只验证静态页面：' + part)
            if e.get('action', '').startswith('ppaction:'):
                raise Unsupported('检测到放映动作/跨页跳转；本版不重映射动作：' + part)

    def inspect_part(self, part):
        if part not in self.data:
            raise Unsupported('源部件关系缺失：' + part)
        if part.endswith('.xml'):
            self.check_xml(part, xml(self.data[part]))

    def alloc(self, source, kind):
        self.counters[kind] = self.counters.get(kind, 0) + 1
        i = self.counters[kind]
        folder, stem, suffix = {
            'notesSlide': ('ppt/notesSlides', 'notesSlide', '.xml'),
            'chart': ('ppt/charts', 'chart', '.xml'),
            'package': ('ppt/embeddings', 'embeddedWorkbook', '.xlsx'),
            'tags': ('ppt/tags', 'copiedTag', '.xml'),
        }[kind]
        candidate = f'{folder}/{stem}{i}{suffix}'
        if kind == 'tags':
            while candidate in self.data or candidate in self.out:
                self.counters[kind] += 1; i = self.counters[kind]
                candidate = f'{folder}/{stem}{i}{suffix}'
        return candidate

    def check_xlsx(self, part):
        if not part.lower().endswith('.xlsx'):
            raise Unsupported('只支持标准图表的嵌入xlsx工作簿：' + part)
        with ZipFile(io.BytesIO(self.data[part])) as z:
            if any('externalLinks/' in n or 'vbaProject' in n or '/embeddings/' in n for n in z.namelist()):
                raise Unsupported('图表工作簿含外链、宏或嵌入对象，拒绝复制：' + part)
            for n in z.namelist():
                if n.endswith('.rels'):
                    for r in xml(z.read(n)):
                        if r.get('TargetMode') == 'External':
                            raise Unsupported('图表工作簿存在外部关系：' + part)

    def clone(self, source, dest, local, root_slide):
        if source in local:
            return local[source]
        local[source] = dest
        self.inspect_part(source)
        self.put(source, dest, self.data[source])
        newrels = []
        for r in self.rels(source):
            rr = deepcopy(r); kind = self.kind(r)
            if r.get('TargetMode') == 'External':
                if kind != 'hyperlink':
                    raise Unsupported(f'外部{kind}关系不在支持范围：{source}')
                newrels.append(rr); continue
            dep = target(source, r.get('Target'))
            if kind == 'slide':
                if source.startswith('ppt/notesSlides/') and dep == root_slide:
                    new = local[root_slide]
                else:
                    raise Unsupported('选中页/依赖含跨页关系，拒绝产生失效跳转：' + source)
            elif kind in MUTABLE:
                if kind == 'package':
                    if not source.startswith('ppt/charts/'):
                        raise Unsupported('图表之外的嵌入包不在支持范围：' + source)
                    self.check_xlsx(dep)
                new = self.clone(dep, self.alloc(dep, kind), local, root_slide)
            elif kind in SHARED:
                new = self.copy_shared(dep)
            else:
                raise Unsupported(f'选中页含未支持关系 {kind}：{source}')
            rr.set('Target', relative(dest, new)); newrels.append(rr)
        self.write_rels(dest, newrels)
        return dest

    def copy_shared(self, part):
        if part in self.shared_done:
            return part
        self.shared_done.add(part)
        self.inspect_part(part)
        blob = self.data[part]
        rels, removed = [], set()
        for r in self.rels(part):
            kind = self.kind(r)
            if r.get('TargetMode') == 'External':
                if kind != 'hyperlink':
                    raise Unsupported(f'共享部件含外部{kind}：{part}')
                rels.append(deepcopy(r)); continue
            dep = target(part, r.get('Target'))
            if kind == 'slideLayout' and part in self.masters and dep not in self.layouts:
                removed.add(r.get('Id')); continue
            if kind not in SHARED and kind != 'tags':
                raise Unsupported(f'版式/母版等依赖含未支持关系 {kind}：{part}')
            self.copy_shared(dep); rels.append(deepcopy(r))
        if removed:
            node = xml(blob)
            for el in list(node.iter(f'{{{P}}}sldLayoutId')):
                if el.get(f'{{{R}}}id') in removed:
                    el.getparent().remove(el)
            blob = dumped(node)
        self.put(part, part, blob)
        self.write_rels(part, rels)
        return part

    def write_rels(self, part, rels):
        if rels:
            node = ET.Element(f'{{{PKG}}}Relationships', nsmap={None: PKG})
            node.extend(rels)
            self.out[rel_path(part)] = dumped(node)

    def build(self):
        node = deepcopy(self.pres_xml)
        lst = node.find(f'{{{P}}}sldIdLst')
        for el in list(lst): lst.remove(el)
        kept, removed_master_ids = [], set()
        for r in self.pres_rels:
            kind = self.kind(r)
            if kind == 'slide': continue
            if r.get('TargetMode') == 'External':
                raise Unsupported('演示文稿级外部关系不在支持范围')
            dep = target(self.pres, r.get('Target'))
            if kind == 'slideMaster' and dep not in self.masters:
                removed_master_ids.add(r.get('Id')); continue
            if kind not in SHARED and kind != 'tags':
                raise Unsupported('演示文稿级未支持关系：' + kind)
            self.copy_shared(dep); kept.append(deepcopy(r))
        for el in list(node.iter(f'{{{P}}}sldMasterId')):
            if el.get(f'{{{R}}}id') in removed_master_ids: el.getparent().remove(el)
        existing_ids = {r.get('Id') for r in kept}
        for i, page in enumerate(self.pages, 1):
            src, dest = self.slides[page-1], f'ppt/slides/slide{i}.xml'
            local = {}
            self.clone(src, dest, local, src)
            rid = f'rIdSelected{i}'
            while rid in existing_ids: rid += '_'
            existing_ids.add(rid)
            r = ET.Element(f'{{{PKG}}}Relationship', Id=rid, Type=R+'/slide', Target=relative(self.pres, dest)); kept.append(r)
            el = deepcopy(self.original_ids[page-1]); el.set('id', str(255+i)); el.set(f'{{{R}}}id', rid); lst.append(el)
            self.mapping.append({'output_page': i, 'source_page': page, 'source_part': src, 'output_part': dest, 'independent_parts': local})
        self.put(self.pres, self.pres, dumped(node)); self.write_rels(self.pres, kept)
        rootrels = []
        for r in self.rels(''):
            kind = self.kind(r)
            if kind == 'officeDocument': rootrels.append(deepcopy(r)); continue
            if r.get('TargetMode') == 'External' or kind not in SHARED:
                raise Unsupported('根关系不在支持范围：' + kind)
            self.copy_shared(target('', r.get('Target'))); rootrels.append(deepcopy(r))
        self.write_rels('', rootrels)
        # Update the scalar slide count. Other document metadata are retained.
        for part, blob in list(self.out.items()):
            if self.ctypes.get(part, '').endswith('extended-properties+xml'):
                app = xml(blob)
                for e in app.iter():
                    if ET.QName(e).localname == 'Slides': e.text = str(len(self.pages))
                self.out[part] = dumped(app)
        types = ET.Element(f'{{{CT}}}Types', nsmap={None: CT})
        for ext, typ in self.defaults.items():
            ET.SubElement(types, f'{{{CT}}}Default', Extension=ext, ContentType=typ)
        for part, typ in sorted(self.ctypes.items()):
            if self.defaults.get(part.rsplit('.', 1)[-1]) != typ:
                ET.SubElement(types, f'{{{CT}}}Override', PartName='/'+part, ContentType=typ)
        self.out['[Content_Types].xml'] = dumped(types)
        buffer = io.BytesIO()
        with ZipFile(buffer, 'w', ZIP_DEFLATED) as z:
            for name, blob in sorted(self.out.items()): z.writestr(name, blob)
        return buffer.getvalue()


def validate_package(raw):
    with ZipFile(io.BytesIO(raw)) as z:
        assert z.testzip() is None
        names = set(z.namelist())
        for name in names:
            if name.endswith('.rels'):
                owner = '' if name == '_rels/.rels' else posixpath.join(posixpath.dirname(posixpath.dirname(name)), posixpath.basename(name)[:-5])
                for r in xml(z.read(name)):
                    if r.get('TargetMode') != 'External' and target(owner, r.get('Target')) not in names:
                        raise RuntimeError('输出存在失效关系：' + name)


def native_snapshot(prs, index):
    slide = prs.slides[index]
    def walk(shapes):
        result = []
        for s in shapes:
            item = {'id': s.shape_id, 'type': str(s.shape_type), 'bounds': [s.left, s.top, s.width, s.height]}
            if s.has_text_frame: item['text'] = s.text
            if s.has_table: item['table'] = [[c.text for c in row.cells] for row in s.table.rows]
            if hasattr(s, 'shapes'): item['children'] = walk(s.shapes)
            if s.has_chart:
                item['chart_xml'] = digest(s.chart.part.blob)
            result.append(item)
        return result
    return {'shapes': walk(slide.shapes), 'notes': slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else None}


def assemble(source, pages, output):
    source, output = Path(source), Path(output)
    if source.suffix.lower() != '.pptx' or output.suffix.lower() != '.pptx':
        raise ValueError('源文件与输出文件都须为.pptx')
    if source.resolve() == output.resolve() or output.exists():
        raise FileExistsError('拒绝同名/覆盖：请使用不存在的新输出路径')
    if not output.parent.is_dir():
        raise FileNotFoundError('输出父目录不存在；先指定已存在的目标目录')
    original_raw, data = load(source)
    worker = Assembler(data, pages)
    assembled = worker.build(); validate_package(assembled)
    # Canonicalize once before declaring a baseline; verify a second save is stable.
    first = Presentation(io.BytesIO(assembled))
    for s in first.slides: list(s.shapes)
    one = io.BytesIO(); first.save(one)
    second = Presentation(io.BytesIO(one.getvalue()))
    for s in second.slides: list(s.shapes)
    two = io.BytesIO(); second.save(two)
    with ZipFile(io.BytesIO(one.getvalue())) as a, ZipFile(io.BytesIO(two.getvalue())) as b:
        if set(a.namelist()) != set(b.namelist()) or any(a.read(n) != b.read(n) for n in a.namelist()):
            raise RuntimeError('重开再保存不稳定；拒绝把此文件作为冻结基线')
    final = two.getvalue(); validate_package(final)
    original_prs = Presentation(io.BytesIO(original_raw))
    result_prs = Presentation(io.BytesIO(final))
    if (original_prs.slide_width, original_prs.slide_height) != (result_prs.slide_width, result_prs.slide_height):
        raise RuntimeError('页面尺寸改变')
    if len(result_prs.slides) != len(pages): raise RuntimeError('输出页数不符')
    for i, p in enumerate(pages):
        if native_snapshot(original_prs, p-1) != native_snapshot(result_prs, i):
            raise RuntimeError(f'第{i+1}页的原生内容、坐标、表格、图表XML或备注发生变化')
    if digest(source.read_bytes()) != digest(original_raw):
        raise RuntimeError('源文件指纹改变，未写输出')
    # Publish only a complete file, using a same-directory temporary and exclusive
    # hard-link creation. This cannot overwrite an existing destination. Unsupported
    # filesystems fail readably; there is no unsafe overwrite fallback.
    temporary, published, primary_error, warnings = None, False, None, []
    try:
        fd, temporary = tempfile.mkstemp(prefix='.ppt-baseline-', suffix='.tmp', dir=output.parent)
        with os.fdopen(fd, 'wb') as f:
            f.write(final); f.flush(); os.fsync(f.fileno())
        os.link(temporary, output); published = True
    except BaseException as exc:
        primary_error = exc
        raise
    finally:
        if temporary is not None:
            try:
                os.unlink(temporary)
            except OSError as cleanup_error:
                if published:
                    warnings.append('输出已完整发布，但临时文件未能清理：' + str(temporary) + '; ' + str(cleanup_error))
                elif primary_error is not None:
                    if hasattr(primary_error, 'add_note'):
                        primary_error.add_note('另有临时文件清理失败：' + str(temporary) + '; ' + str(cleanup_error))
                else:
                    raise
    return {'status': 'created; actual rendering still required', 'source': str(source.resolve()),
            'source_sha256': digest(original_raw), 'source_pages': pages,
            'output': str(output.resolve()), 'output_sha256': digest(final),
            'output_page_count': len(pages), 'mapping': worker.mapping, 'warnings': warnings,
            'dependency_check': 'pass', 'two_save_stability': 'pass',
            'native_content_geometry_notes_and_chart_xml': 'equal',
            'limits': ['单一参考；原件只读；拒绝覆盖',
                       '媒体/版式/母版共享，幻灯片/备注/图表/图表工作簿逐副本独立',
                       '分享前核对保留的备注、超链接和文档属性',
                       '未证明实际画面、用户软件交互播放或客户认可；须另行渲染核对']}


def parse_pages(value):
    try:
        result = json.loads(value) if value.strip().startswith('[') else [int(x.strip()) for x in value.split(',')]
        if not isinstance(result, list) or any(type(x) is not int for x in result): raise ValueError()
        return result
    except (ValueError, json.JSONDecodeError):
        raise argparse.ArgumentTypeError('页号用2,3,2或[2,3,2]；只能含整数')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', required=True, type=Path)
    parser.add_argument('--pages', required=True, type=parse_pages)
    parser.add_argument('--output', required=True, type=Path)
    args = parser.parse_args()
    try:
        print(json.dumps(assemble(args.source, args.pages, args.output), ensure_ascii=False, indent=2)); return 0
    except (OSError, ValueError, RuntimeError, KeyError, BadZipFile, ET.XMLSyntaxError) as exc:
        parser.exit(2, f'未生成交付文件：{exc}\n')


if __name__ == '__main__':
    raise SystemExit(main())
