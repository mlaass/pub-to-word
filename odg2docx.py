#!/usr/bin/env python3
"""Rebuild ODF Draw pages as editable, page-anchored Word shapes."""
import argparse
import io
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn
from docx.shared import Emu
from docx.opc.part import Part
from docx.opc.constants import RELATIONSHIP_TYPE as RT

NS = {'draw': 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
      'style': 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
      'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
      'fo': 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
      'svg': 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
      'xlink': 'http://www.w3.org/1999/xlink',
      'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0'}
nsmap.update({'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
              'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
              'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
              'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture'})

def attr(el, name, default=None):
    p, n = name.split(':'); return el.get('{%s}%s' % (NS[p], n), default)

def elem(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        name = k.replace('_', ':')
        e.set(qn(name) if ':' in name else name, str(v))
    return e

def length(value, default=0):
    if not value: return default
    m = re.fullmatch(r'\s*([+-]?[\d.]+)\s*(cm|mm|in|pt|pc|px)?\s*', value)
    if not m: return default
    return round(float(m.group(1)) * {'cm': 360000, 'mm': 36000, 'in': 914400,
                                        'pt': 12700, 'pc': 152400, 'px': 9525, None: 1}[m.group(2)])

def rect(el):
    return tuple(length(attr(el, 'svg:' + a)) for a in ('x', 'y', 'width', 'height'))

class Source:
    def __init__(self, path):
        self.path = Path(path)
        self.zip = zipfile.ZipFile(path) if self.path.is_file() else None
    def read(self, name):
        name = name.removeprefix('./')
        if self.zip: return self.zip.read(name)
        return (self.path / name).read_bytes()

class Converter:
    def __init__(self, source):
        self.source = Source(source)
        self.content = etree.fromstring(self.source.read('content.xml'))
        self.styles_xml = etree.fromstring(self.source.read('styles.xml'))
        self.styles, self.fonts, self.fills = {}, {}, {}
        for root in (self.styles_xml, self.content):
            for fill in root.xpath('.//draw:fill-image', namespaces=NS):
                self.fills[attr(fill, 'draw:name')] = attr(fill, 'xlink:href')
            for face in root.xpath('.//style:font-face', namespaces=NS):
                self.fonts[attr(face, 'style:name')] = attr(face, 'svg:font-family', '').strip("'\"")
            for style in root.xpath('.//style:style', namespaces=NS):
                self.styles[attr(style, 'style:name')] = style
        self.doc = Document()
        self.pages = self.content.xpath('.//draw:page', namespaces=NS)
        self.objects = []
        self.skipped = []
        self.counts = {'text boxes': 0, 'images': 0, 'shapes': 0}
        self.shape_id = 0

    def properties(self, name, kind, seen=None):
        seen = seen or set()
        if not name or name in seen or name not in self.styles: return {}
        seen.add(name); style = self.styles[name]
        props = self.properties(attr(style, 'style:parent-style-name'), kind, seen)
        child = style.find('style:' + kind + '-properties', NS)
        if child is not None: props.update(child.attrib)
        return props

    def page_layout(self, page):
        master = attr(page, 'draw:master-page-name')
        matches = self.styles_xml.xpath('.//style:master-page[@style:name=$n]', namespaces=NS, n=master)
        layout = attr(matches[0], 'style:page-layout-name') if matches else None
        matches = self.styles_xml.xpath('.//style:page-layout[@style:name=$n]/style:page-layout-properties', namespaces=NS, n=layout)
        return matches[0] if matches else None

    def collect(self):
        def walk(node, page):
            for child in node:
                tag = etree.QName(child).localname
                if tag == 'g':
                    walk(child, page)
                elif tag == 'frame':
                    box = child.find('draw:text-box', NS); image = child.find('draw:image', NS)
                    if box is not None:
                        siblings = child.getparent().findall('draw:polygon', NS)
                        frame_rect = rect(child)
                        matching = [p for p in siblings if rect(p)[:2] == frame_rect[:2]]
                        polygon_rect = rect(matching[0]) if matching else frame_rect
                        geometry = polygon_rect
                        # ODF text content includes explicit spaces and line breaks.
                        plain = self.plain(box).strip()
                        self.objects.append(dict(kind='text', page=page, el=box, rect=geometry, frame_rect=frame_rect, polygon_rect=polygon_rect, plain=plain))
                    elif image is not None:
                        self.objects.append(dict(kind='image', page=page, el=image, rect=rect(child)))
                elif tag in ('polygon', 'rect', 'line'):
                    # A polygon paired with text is the text box boundary, not a separate object.
                    if tag == 'polygon' and any(rect(f)[:2] == rect(child)[:2] for f in child.getparent().xpath('./draw:frame[draw:text-box]', namespaces=NS)): continue
                    props = self.properties(attr(child, 'draw:style-name'), 'graphic')
                    if tag == 'line':
                        x1, y1, x2, y2 = (length(attr(child, 'svg:' + n)) for n in ('x1', 'y1', 'x2', 'y2'))
                        geometry = (min(x1, x2), min(y1, y2), max(abs(x2-x1), 1), max(abs(y2-y1), 1))
                        self.objects.append(dict(kind='line', page=page, el=child, rect=geometry, props=props, flip=(x2-x1)*(y2-y1)<0))
                    elif props.get('{%s}fill' % NS['draw']) == 'bitmap':
                        href = self.fills.get(props.get('{%s}fill-image-name' % NS['draw']))
                        if href: self.objects.append(dict(kind='image', page=page, href=href, rect=rect(child)))
                        else: self.skipped.append('bitmap fill missing image reference')
                    elif props.get('{%s}fill' % NS['draw']) == 'solid':
                        self.objects.append(dict(kind='shape', page=page, el=child, rect=rect(child), props=props))
        for i, page in enumerate(self.pages): walk(page, i)
        texts = [o for o in self.objects if o['kind'] == 'text' and o['plain']]
        groups = {}
        for obj in texts:
            normalized = ' '.join(obj['plain'].split())
            # Split by page: templates repeat identical placeholder stories on
            # different pages; cross-page continuations become separate boxes (known gap).
            groups.setdefault((obj['page'], normalized), []).append(obj)
        self.chains = []
        for group in groups.values():
            if len(group) < 2 or not any(o['frame_rect'][3] - o['polygon_rect'][3] > 108000 for o in group):
                continue
            ordered = sorted(group, key=lambda o: (o['page'], o['rect'][0], o['rect'][1]))
            chain_id = len(self.chains) + 1
            for seq, obj in enumerate(ordered):
                obj.update(chain=chain_id, seq=seq, story=ordered[0]['el'])
            self.chains.append(ordered)
        for obj in (o for o in self.objects if o['kind'] == 'text'):
            if 'chain' not in obj:
                x, y, w, h = obj['rect']
                obj['rect'] = (x, y, w, max(h, obj['frame_rect'][3]))

    def plain(self, el):
        parts = []
        def visit(n):
            if n.text: parts.append(n.text)
            for c in n:
                tag = etree.QName(c).localname
                if tag == 's': parts.append(' ' * int(attr(c, 'text:c', '1')))
                elif tag == 'tab': parts.append('\t')
                elif tag == 'line-break': parts.append('\n')
                else: visit(c)
                if c.tail: parts.append(c.tail)
            if etree.QName(n).localname in ('p', 'h'): parts.append('\n')
        visit(el); return ''.join(parts)

    def run_properties(self, props):
        rpr = elem('w:rPr')
        font = props.get('{%s}font-name' % NS['style'])
        if font:
            name = self.fonts.get(font, font)
            rpr.append(elem('w:rFonts', w_ascii=name, w_hAnsi=name, w_cs=name))
        size = length(props.get('{%s}font-size' % NS['fo']))
        if size: rpr.append(elem('w:sz', w_val=max(1, round(size / 6350))))
        for key, tag, expected in [('font-weight', 'b', 'bold'), ('font-style', 'i', 'italic')]:
            value = props.get('{%s}%s' % (NS['fo'], key))
            if value is not None: rpr.append(elem('w:' + tag, w_val='1' if value == expected else '0'))
        color = props.get('{%s}color' % NS['fo'], '')
        if re.fullmatch('#[0-9a-fA-F]{6}', color): rpr.append(elem('w:color', w_val=color[1:]))
        return rpr

    def text_content(self, box):
        content = elem('w:txbxContent')
        paras = box.xpath('.//text:p | .//text:h', namespaces=NS)
        for para in paras:
            p = elem('w:p'); ppr = elem('w:pPr')
            style = attr(para, 'text:style-name')
            pp = self.properties(style, 'paragraph')
            align = pp.get('{%s}text-align' % NS['fo'])
            if align in ('left', 'right', 'center', 'justify', 'start', 'end'):
                ppr.append(elem('w:jc', w_val={'justify':'both','start':'left','end':'right'}.get(align, align)))
            ppr.append(elem('w:spacing', w_before='0', w_after='0'))
            p.append(ppr)
            base = self.properties(style, 'text')
            def add_text(value, props):
                if not value: return
                run = elem('w:r'); run.append(self.run_properties(props))
                t = elem('w:t'); t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); t.text = value
                run.append(t); p.append(run)
            def visit(n, props):
                add_text(n.text, props)
                for c in n:
                    tag = etree.QName(c).localname
                    cp = dict(props); cp.update(self.properties(attr(c, 'text:style-name'), 'text'))
                    if tag == 's': add_text(' ' * int(attr(c, 'text:c', '1')), cp)
                    elif tag in ('tab', 'line-break'):
                        run = elem('w:r'); run.append(self.run_properties(cp)); run.append(elem('w:tab' if tag == 'tab' else 'w:br')); p.append(run)
                    else: visit(c, cp)
                    add_text(c.tail, props)
            visit(para, base); content.append(p)
        if not len(content): content.append(elem('w:p'))
        return content

    def anchor(self, paragraph, obj, behind=False):
        x, y, w, h = obj['rect']; w, h = max(1, w), max(1, h)
        self.shape_id += 1
        run = paragraph.add_run(); drawing = elem('w:drawing'); run._r.append(drawing)
        anchor = elem('wp:anchor', distT='0', distB='0', distL='0', distR='0', simplePos='0',
                      relativeHeight=str(self.shape_id), behindDoc='1' if behind else '0', locked='0', layoutInCell='1', allowOverlap='1')
        drawing.append(anchor); anchor.append(elem('wp:simplePos', x='0', y='0'))
        for axis, pos in [('H', x), ('V', y)]:
            position = elem('wp:position' + axis, relativeFrom='page'); offset = elem('wp:posOffset'); offset.text = str(pos); position.append(offset); anchor.append(position)
        anchor.append(elem('wp:extent', cx=w, cy=h)); anchor.append(elem('wp:effectExtent', l='0', t='0', r='0', b='0'))
        anchor.append(elem('wp:wrapNone')); anchor.append(elem('wp:docPr', id=self.shape_id, name='Object %d' % self.shape_id))
        anchor.append(elem('wp:cNvGraphicFramePr'))
        graphic = elem('a:graphic'); data = elem('a:graphicData'); graphic.append(data); anchor.append(graphic)
        return data, w, h

    def shape(self, paragraph, obj):
        kind = obj['kind']; data, w, h = self.anchor(paragraph, obj, kind != 'text')
        data.set('uri', nsmap['wps']); wsp = elem('wps:wsp'); data.append(wsp)
        wsp.append(elem('wps:cNvSpPr', txBox='1' if kind == 'text' else '0'))
        sppr = elem('wps:spPr'); wsp.append(sppr)
        xfrm = elem('a:xfrm', flipV='1' if obj.get('flip') else '0'); sppr.append(xfrm)
        xfrm.append(elem('a:off', x='0', y='0')); xfrm.append(elem('a:ext', cx=w, cy=h))
        geom = elem('a:prstGeom', prst='line' if kind == 'line' else 'rect'); geom.append(elem('a:avLst')); sppr.append(geom)
        if kind == 'shape':
            color = obj['props'].get('{%s}fill-color' % NS['draw'], '#ffffff').lstrip('#')
            fill = elem('a:solidFill'); fill.append(elem('a:srgbClr', val=color)); sppr.append(fill)
        else: sppr.append(elem('a:noFill'))
        line = elem('a:ln'); sppr.append(line)
        if kind == 'line':
            color = obj['props'].get('{%s}stroke-color' % NS['svg'], '#000000').lstrip('#')
            fill = elem('a:solidFill'); fill.append(elem('a:srgbClr', val=color)); line.append(fill)
        else: line.append(elem('a:noFill'))
        if kind == 'text':
            if obj.get('seq', 0) == 0:
                tx = elem('wps:txbx')
                if 'chain' in obj: tx.set('id', str(obj['chain']))
                tx.append(self.text_content(obj.get('story', obj['el']))); wsp.append(tx)
            else: wsp.append(elem('wps:linkedTxbx', id=obj['chain'], seq=obj['seq']))
            wsp.append(elem('wps:bodyPr', wrap='square', lIns='36000', rIns='36000', tIns='36000', bIns='36000'))
            self.counts['text boxes'] += 1
        else:
            wsp.append(elem('wps:bodyPr')); self.counts['shapes'] += 1

    def picture(self, paragraph, obj):
        href = obj.get('href') or attr(obj['el'], 'xlink:href', '')
        try:
            raw = self.source.read(href)
            ext = Path(href).suffix.lower().lstrip('.')
            if ext in ('wmf', 'emf'):
                package = self.doc.part.package
                name = package.next_partname('/word/media/image%d.' + ext)
                part = Part(name, 'image/x-' + ext, raw, package)
                rid = self.doc.part.relate_to(part, RT.IMAGE)
                data, w, h = self.anchor(paragraph, obj)
                data.set('uri', nsmap['pic'])
                pic = elem('pic:pic'); data.append(pic)
                nv = elem('pic:nvPicPr'); pic.append(nv)
                nv.append(elem('pic:cNvPr', id='0', name=Path(href).name))
                nv.append(elem('pic:cNvPicPr'))
                fill = elem('pic:blipFill'); pic.append(fill)
                fill.append(elem('a:blip', r_embed=rid))
                stretch = elem('a:stretch'); stretch.append(elem('a:fillRect')); fill.append(stretch)
                sp = elem('pic:spPr'); pic.append(sp)
                xfrm = elem('a:xfrm'); sp.append(xfrm)
                xfrm.append(elem('a:off', x='0', y='0')); xfrm.append(elem('a:ext', cx=w, cy=h))
                geom = elem('a:prstGeom', prst='rect'); geom.append(elem('a:avLst')); sp.append(geom)
            else:
                inline = self.doc.part.new_pic_inline(io.BytesIO(raw), max(1, obj['rect'][2]), max(1, obj['rect'][3]))
                data, _, _ = self.anchor(paragraph, obj)
                original = inline.graphic.graphicData
                data.set('uri', original.get('uri'))
                for child in list(original): data.append(child)
            self.counts['images'] += 1
        except (OSError, ValueError, KeyError, NotImplementedError, zipfile.BadZipFile) as exc:
            self.skipped.append('image %s: %s' % (href, exc))

    def convert(self, output):
        self.collect()
        for i, page in enumerate(self.pages):
            layout = self.page_layout(page)
            if i == 0 and layout is not None:
                section = self.doc.sections[0]
                w, h = length(attr(layout, 'fo:page-width'), 7560000), length(attr(layout, 'fo:page-height'), 10692000)
                section.orientation = WD_ORIENT.LANDSCAPE if w > h else WD_ORIENT.PORTRAIT
                section.page_width, section.page_height = Emu(w), Emu(h)
                section.left_margin = section.right_margin = section.top_margin = section.bottom_margin = Emu(0)
            p = self.doc.add_paragraph()
            p.paragraph_format.space_before = p.paragraph_format.space_after = Emu(0)
            for obj in (o for o in self.objects if o['page'] == i):
                if obj['kind'] == 'image': self.picture(p, obj)
                else: self.shape(p, obj)
            if i < len(self.pages)-1:
                run = p.add_run(); run._r.append(elem('w:br', w_type='page'))
        Path(output).parent.mkdir(parents=True, exist_ok=True)
        self.doc.save(output)
        print('Pages: %d; text boxes: %d; chains: %d %s; images: %d; shapes: %d; skipped: %d' %
              (len(self.pages), self.counts['text boxes'], len(self.chains),
               [len(c) for c in self.chains], self.counts['images'], self.counts['shapes'], len(self.skipped)))
        for chain in self.chains:
            print('Chain %d (%d boxes): %s' % (chain[0]['chain'], len(chain), ' '.join(chain[0]['plain'].split())[:30]))
        for message in self.skipped: print('Skipped:', message, file=sys.stderr)

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', help='ODG archive or unpacked ODG directory')
    parser.add_argument('output', help='output DOCX file')
    args = parser.parse_args()
    Converter(args.input).convert(args.output)
