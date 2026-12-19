"""Optional native PowerPoint helpers. Units are pt. No intermediate slide specification."""
from __future__ import annotations

from copy import deepcopy
from io import BytesIO

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.parts.chart import ChartPart
from pptx.parts.embeddedpackage import EmbeddedXlsxPart
from pptx.util import Pt

def frame(shape):
    """Effective bounds, including master and layout inheritance."""
    return tuple(round(v.pt, 1) if v is not None else None
                 for v in (shape.left, shape.top, shape.width, shape.height))

def move(shape, box):
    # A partial transform can set the other three inherited coordinates to zero.
    shape.left, shape.top, shape.width, shape.height = map(Pt, box)
    return shape

def _copy(node, old, new, chart=False):
    """Rebind embedded art and remove stale navigation to sample slides."""
    node = deepcopy(node)
    for link in node.xpath('.//a:hlinkClick|.//a:hlinkHover'):
        link.getparent().remove(link)
    for el in node.iter():
        for key, rid in list(el.attrib.items()):
            if not key.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'):
                continue
            rel = old.part.rels[rid]
            if chart and not rel.is_external and rel.reltype.endswith('/chart'):
                part, pkg = rel.target_part, new.part.package
                book = part.chart_workbook.xlsx_part
                if book is None or len(part.rels)!=1 or not book.partname.endswith('.xlsx'):
                    raise ValueError('Rebuild a linked or compound chart directly from verified data')
                duplicate = ChartPart.load(pkg.next_partname(ChartPart.partname_template),part.content_type,pkg,part.blob)
                duplicate.chart_workbook.xlsx_part = EmbeddedXlsxPart.new(book.blob,pkg)
                el.set(key,new.part.relate_to(duplicate,rel.reltype))
                continue
            if rel.is_external or not rel.reltype.endswith('/image'):
                raise ValueError(f'Cannot copy {rel.reltype.split("/")[-1]} reference. Select fixed, embedded art only.')
            _, target = new.part.get_or_add_image_part(BytesIO(rel.target_part.blob))
            el.set(key, target)
    return node

def furniture(slides, width, height):
    """Classify top-level objects per sample. Never transfer an ID between samples."""
    from collections import Counter
    import re
    def label(sh):
        return ' '.join(t.strip() for t in sh._element.xpath('.//a:t/text()') if t.strip())
    counts = Counter(t for s in slides for t in set(label(o) for o in s.shapes if not o.is_placeholder))
    result = []
    for i,s in enumerate(slides,1):
        fixed, folios, review, reserved = [], [], [], []
        for sh in s.shapes:
            name, txt, box = sh.name.casefold(), label(sh), frame(sh)
            kind = sh.placeholder_format.type.name if sh.is_placeholder else ''
            if kind in ('TITLE','CENTER_TITLE','SUBTITLE','FOOTER','SLIDE_NUMBER','DATE','HEADER'):
                reserved.append(box)
            if kind and kind not in ('SLIDE_NUMBER','FOOTER','HEADER'): continue
            if None in box or sh.has_chart or sh.has_table or sh._element.xpath('.//c:chart|.//a:tbl'):
                review.append(sh.shape_id)
                continue
            x,y,w,h = box
            edge = y+h <= height*.18 or y >= height*.81
            side = w <= width*.18 and (x <= width*.05 or x+w >= width*.95)
            dynamic = sh._element.xpath('.//a:fld[@type="slidenum"]')
            is_num = (txt.isdecimal() and len(txt)<=3 and edge and w<=width*.2 and
                      (int(txt)==i or re.search(r'folio|sequence|page|页码',name)))
            mark = re.search(r'logo|brand|monogram|imprint|ribbon|accent|separator|rule|spine|band|marker|lead|页脚|标识|徽标|导航',name)
            prompt = re.search(r'example|sample|placeholder|replace|示例|样例|替换|请填|点击添加',txt,re.I)
            if dynamic or kind=='SLIDE_NUMBER' or is_num:
                if not dynamic and txt.isdecimal() and sh.has_text_frame: folios.append(sh.shape_id)
            elif txt:
                if prompt or not (edge and (counts[txt]>1 or kind in ('FOOTER','HEADER') or mark)):
                    review.append(sh.shape_id)
                    continue
            elif not (side or (mark and (edge or min(w,h) <= min(width,height)*.05)) or
                      (edge and (min(w,h)<=height*.02 or (w<width*.15 and h<height*.12)))):
                review.append(sh.shape_id)
                continue
            fixed.append(sh.shape_id)
            if not kind: reserved.append(box)
        result.append(dict(keep=fixed,folios=folios,review=review,reserved=reserved))
    return result

ROLES = {'title':('TITLE','CENTER_TITLE'), 'subtitle':('SUBTITLE',),
         'body':('BODY','OBJECT','VERTICAL_BODY'), 'figure':('PICTURE','OBJECT'),
         'table':('TABLE','OBJECT'), 'chart':('CHART','OBJECT')}

def usable(box):
    return None not in box and min(box[2:])>0

def free_box(boxes, occupied, gap=5):
    """Largest available rectangle inside a real slot, after subtracting used regions."""
    for a,b,c,d in occupied:
        pieces=[]
        for x,y,w,h in boxes:
            if a>=x+w or b>=y+h or a+c<=x or b+d<=y:
                pieces.append((x,y,w,h))
                continue
            options=[(x,y,w,b-y-gap),(x,b+d+gap,w,y+h-b-d-gap),
                     (x,y,a-x-gap,h),(a+c+gap,y,x+w-a-c-gap,h)]
            pieces.extend(r for r in options if min(r[2:])>0)
        boxes=sorted(set(pieces),key=lambda r:r[2]*r[3],reverse=True)[:32]
    return max(boxes,key=lambda r:r[2]*r[3],default=None)

class Book:
    """Create a new deck on real template relationships. Use Presentation for local edits."""
    def __init__(self, template):
        self.prs = Presentation(str(template))
        self.samples = list(self.prs.slides)
        self.review, self._regions = [], {}
        ids = self.prs.slides._sldIdLst
        for item in list(ids):
            self.prs.part.drop_rel(item.rId)
            ids.remove(item)

    def page(self, sample, keep=None, auto=False, number=None):
        """Copy a 1-based sample. Explicit keep replaces inference, including keep=[]."""
        if not 1 <= sample <= len(self.samples): raise IndexError('sample is a 1-based slide number')
        old = self.samples[sample-1]
        hints = furniture(self.samples,self.prs.slide_width.pt,self.prs.slide_height.pt)[sample-1] if auto else {}
        infer = auto and keep is None
        keep = set(hints.get('keep',[]) if infer else keep or [])
        if infer and hints['review']: self.review.append(f"sample {sample}: inspect skipped ids {hints['review']}")
        new = self.prs.slides.add_slide(old.slide_layout)
        tree = new.shapes._spTree
        if 'showMasterSp' in old._element.attrib: new._element.set('showMasterSp',old._element.get('showMasterSp'))
        bg = old._element.cSld.find(qn('p:bg'))
        if bg is not None: new._element.cSld.insert(0,_copy(bg,old,new))
        # Rebuild the sample stacking order. Only fresh inherited slots may need new IDs.
        slots = {p.placeholder_format.idx:p for p in new.placeholders}
        for p in list(new.shapes): tree.remove(p._element)
        inherited = []
        for sh in old.shapes:
            ph = sh.is_placeholder
            idx = sh.placeholder_format.idx if ph else None
            slot = slots.pop(idx,None)
            if (ph and sh.has_text_frame) or sh.shape_id in keep:
                try: el = _copy(sh._element,old,new,sh.has_chart)
                except (KeyError,ValueError,AttributeError) as exc:
                    if not infer: raise
                    self.review.append(f'sample {sample} id {sh.shape_id}: {exc}')
                    if slot is not None: slots[idx]=slot
                    continue
                tree.insert_element_before(el,'p:extLst')
                if ph and sh.has_text_frame and sh.shape_id not in keep: put(new.shapes._shape_factory(el),'')
            elif slot is not None:
                inherited.append(slot)
                tree.insert_element_before(slot._element,'p:extLst')
        for slot in slots.values():
            inherited.append(slot)
            tree.insert_element_before(slot._element,'p:extLst')
        reserved = {int(v) for v in old._element.xpath('.//p:cNvPr/@id')}
        for p in inherited:
            if p.shape_id in reserved:
                n=max(reserved)+1
                p._element.xpath('.//p:cNvPr')[0].set('id',str(n))
            reserved.add(p.shape_id)
        if auto:
            if number is None: number=sum(s._element.get('show') not in ('0','false','off') for s in self.prs.slides)
            for i in keep.intersection(hints['folios']):
                target=by_id(new,i)
                put(target,str(number).zfill(len(target.text.strip())) if target.text.strip().startswith('0') else str(number))
        self._regions[new.part]=[frame(p) for p in new.placeholders if p.placeholder_format.type.name in
                                 ('BODY','OBJECT','PICTURE','CHART','TABLE','VERTICAL_BODY') and usable(frame(p))]
        return new

    def slot(self, slide, role):
        """Prefer a matching, unfilled native placeholder. Return None if none exists."""
        types=ROLES[{'picture':'figure','image':'figure','text':'body'}.get(role,role)]
        choices=[p for p in slide.placeholders if p.placeholder_format.type.name in types and
                 p.has_text_frame and not p.text.strip() and usable(frame(p))]
        if not choices: self.review.append(f'{slide.slide_layout.name}: no empty {role} slot, use region or a different layout')
        return min(choices,key=lambda p:(types.index(p.placeholder_format.type.name),-p.width*p.height,p.left),default=None)

    def region(self, slide, role='figure'):
        """Use unoccupied template space. Never return a zero-size box or overlap an existing claim."""
        if role in ('title','subtitle'): return frame(self.slot(slide,role))
        dims=self._regions.get(slide.part) or [frame(p) for p in slide.placeholders if
            p.placeholder_format.type.name in ('BODY','OBJECT','PICTURE','CHART','TABLE') and usable(frame(p))]
        used=[frame(s) for s in slide.shapes if usable(frame(s)) and
              (not s.is_placeholder or not s.has_text_frame or s.text.strip() or s.placeholder_format.type.name in ROLES['title'])]
        if not dims:
            w,h=self.prs.slide_width.pt,self.prs.slide_height.pt
            dims=[(.06*w,.16*h,.88*w,.72*h)]
            self.review.append('No content bounds. Verify inferred margins and master art.')
        prior=len(self.review)
        slot=self.slot(slide,role)
        if slot is None: del self.review[prior:]
        box=free_box([frame(slot)],used) if slot is not None else None
        box=box or free_box(dims,used)
        if not box: raise ValueError('No free region. Shorten or resize a text box, or change layout.')
        return box

    @staticmethod
    def capacity(shape,size=24):
        """Estimate wrapped lines, without changing the text or size."""
        from math import ceil
        from unicodedata import east_asian_width
        tf=shape.text_frame
        w=max(1,shape.width.pt-tf.margin_left.pt-tf.margin_right.pt)
        h=max(1,shape.height.pt-tf.margin_top.pt-tf.margin_bottom.pt)
        lines=sum(max(1,ceil(sum(1 if east_asian_width(c) in 'WF' else .54 for c in line)*size/w))
                  for line in shape.text.replace('\v','\n').split('\n'))
        limit=int(h/(size*1.2))
        return dict(review=lines>limit,lines=lines,max_lines=limit)

def by_id(slide, shape_id):
    return next(s for s in slide.shapes if s.shape_id == shape_id)

def put(shape, text, size=None, color=None, bold=None, latin=None, ea=None, box=None, align=None):
    """Replace content while retaining the first paragraph and run style. Works on table cells too."""
    if box is not None:
        move(shape, box)
    tf = shape.text_frame
    p = tf.paragraphs[0]
    src = next((r for r in p.runs if r.text), p.runs[0] if p.runs else None)
    style = deepcopy(src._r.rPr) if src is not None and src._r.rPr is not None else None
    props = deepcopy(p._p.pPr) if p._p.pPr is not None else None
    tf.clear()
    for i, line in enumerate(str(text).split('\n')):
        if i:
            p = tf.add_paragraph()
            if props is not None:
                p._p.insert(0, deepcopy(props))
        if align is not None:
            p.alignment = align
        r = p.add_run()
        if style is not None:
            r._r.insert(0, deepcopy(style))
        r.text = line
        if size is not None: r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor.from_string(color.lstrip('#'))
        if bold is not None: r.font.bold = bold
        if latin: r.font.name = latin
        if ea:
            rp = r._r.get_or_add_rPr()
            f = rp.find(qn('a:ea'))
            if f is None:
                f = OxmlElement('a:ea')
                rp.insert_element_before(f, 'a:cs', 'a:sym', 'a:hlinkClick', 'a:extLst')
            f.set('typeface', ea)
    return shape

def text(slide, box, words, **style):
    s = slide.shapes.add_textbox(*map(Pt, box))
    tf = s.text_frame
    tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = 0
    tf.word_wrap = True
    tf.auto_size = None
    return put(s, words, **style)

def _target(slide, box, kind):
    if not getattr(box, 'is_placeholder', False): return box, None
    if (box.part is not slide.part or box.placeholder_format.type.name not in ('OBJECT',kind)
        or not box.has_text_frame or box.text.strip()):
        raise ValueError(f'Use an empty {kind} or OBJECT placeholder on this slide, or pass a box')
    dims = frame(box)
    if None in dims or min(dims[2:])<=0: raise ValueError('Set all four placeholder bounds first')
    return dims, box

def _fill(shape, slot):
    if slot is not None:
        # Preserve the placeholder index and z-order. Do not leave a duplicate prompt underneath.
        shape.name = slot.name
        slot._replace_placeholder_with(shape._element)
    return shape

def carry(slide, source, box):
    """Copy one old top-level object. Charts receive independent data. Groups scale uniformly."""
    if source._element.getparent().tag!=qn('p:spTree'):
        raise ValueError('Select the whole top-level group')
    kind = 'CHART' if source.has_chart else 'TABLE' if source.has_table else 'OBJECT'
    if kind=='OBJECT' and getattr(box,'is_placeholder',False):
        raise ValueError('Pass frame(ph) or a box for groups and drawings')
    box,slot = _target(slide,box,kind)
    el = _copy(source._element,source,slide,source.has_chart)
    for ph in el.xpath('.//p:ph'): ph.getparent().remove(ph)
    start = slide.shapes._next_shape_id
    ids = {}
    for n,pr in enumerate(el.xpath('.//p:cNvPr'),start):
        ids[pr.get('id')] = str(n)
        pr.set('id',str(n))
    for ref in el.xpath('.//a:stCxn|.//a:endCxn'):
        if ref.get('id') in ids: ref.set('id',ids[ref.get('id')])
        else: ref.getparent().remove(ref)
    shape = slide.shapes._shape_factory(el)
    x,y,w,h = box
    if source.has_table:
        t = shape.table
        for cells,dim,total in ((t.columns,'width',w),(t.rows,'height',h)):
            sizes = [getattr(c,dim) for c in cells]
            for c,v in zip(cells,sizes): setattr(c,dim,Pt(total*v/sum(sizes)))
    elif not source.has_chart and source.width and source.height:
        scale = min(w/source.width,h/source.height)
        a,b = scale*source.width,scale*source.height
        x,y,w,h = x+(w-a)/2,y+(h-b)/2,a,b
    move(shape,(x,y,w,h))
    slide.shapes._spTree.insert_element_before(el,'p:extLst')
    return _fill(shape,slot)

def picture(slide, source, box):
    """Contain a full image, even when the source DPI differs by axis."""
    (x, y, w, h), slot = _target(slide,box,'PICTURE')
    with Image.open(source) as im: iw, ih = im.size
    scale = min(w/iw, h/ih)
    a, b = iw*scale, ih*scale
    if hasattr(source, 'seek'): source.seek(0)
    else: source = str(source)
    return _fill(slide.shapes.add_picture(source, *map(Pt, (x+(w-a)/2, y+(h-b)/2, a, b))),slot)

def table(slide, grid, box, widths=None, head='183B57', ink='142A3B', tint='EDF3F6',
          size=16, ea=None, latin=None):
    """Editable table. Widths are relative weights. Customize the returned native Table."""
    nc = len(grid[0])
    if any(len(row)!=nc for row in grid) or (widths is not None and len(widths)!=nc):
        raise ValueError('Table column counts differ')
    box, slot = _target(slide,box,'TABLE')
    t = _fill(slide.shapes.add_table(len(grid), nc, *map(Pt, box)),slot).table
    if widths:
        for c, weight in zip(t.columns, widths):
            c.width = Pt(box[2]*weight/sum(widths))
    for i,row in enumerate(grid):
        for j,value in enumerate(row):
            c = t.cell(i,j)
            c.fill.solid()
            c.fill.fore_color.rgb = RGBColor.from_string(head if i==0 else tint if i%2==0 else 'FFFFFF')
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_top = c.margin_bottom = Pt(2)
            put(c, value, size, 'FFFFFF' if i==0 else ink, i==0, latin, ea,
                align=PP_ALIGN.RIGHT if j else PP_ALIGN.LEFT)
    return t

def record(result, slide, number, talk, claim, source, change, **details):
    """Write one talk and its two public result entries together. No private slide format."""
    slide.notes_slide.notes_text_frame.text = talk
    result.setdefault('evidence_map', []).append(dict(slide=number,claim=claim,source_loc=source,**details))
    result.setdefault('change_records', []).append(dict(slide=number,layout=slide.slide_layout.name,change=change))
