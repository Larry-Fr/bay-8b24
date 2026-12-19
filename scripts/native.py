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

class Book:
    """Open a real template. Select fixed slide-level art explicitly by shape_id."""
    def __init__(self, template):
        self.prs = Presentation(str(template))
        self.samples = list(self.prs.slides)
        ids = self.prs.slides._sldIdLst
        for item in list(ids):
            self.prs.part.drop_rel(item.rId)
            ids.remove(item)

    def page(self, sample, keep=()):
        """Reproduce a 1-based sample on its own layout, clearing all text placeholders."""
        if not 1 <= sample <= len(self.samples):
            raise IndexError('sample is a 1-based slide number')
        old = self.samples[sample-1]
        new = self.prs.slides.add_slide(old.slide_layout)
        tree = new.shapes._spTree
        # Keep the layout's complete placeholder inventory.  Older versions
        # removed every shape and copied only text placeholders, which dropped
        # empty picture/table/object slots from occupied sample slides.  Those
        # slots are part of the real template and are needed for later edits.
        for sp in list(new.shapes):
            if not sp.is_placeholder:
                tree.remove(sp._element)
        if 'showMasterSp' in old._element.attrib:
            new._element.set('showMasterSp', old._element.get('showMasterSp'))
        bg = old._element.cSld.find(qn('p:bg'))
        if bg is not None:
            new._element.cSld.insert(0, _copy(bg, old, new))
        for sp in old.shapes:
            if sp.is_placeholder and (sp.has_text_frame or sp.shape_id in keep):
                # Replace the inherited slot only when the sample has a
                # text placeholder or the caller explicitly asks to carry its
                # sample content.  Otherwise the empty layout slot remains.
                try:
                    target = next(p for p in new.placeholders
                                  if p.placeholder_format.idx == sp.placeholder_format.idx)
                    tree.remove(target._element)
                except StopIteration:
                    pass
                el = _copy(sp._element, old, new)
                tree.insert_element_before(el, 'p:extLst')
            elif sp.shape_id in keep:
                tree.insert_element_before(_copy(sp._element, old, new), 'p:extLst')
        for ph in new.placeholders:
            if ph.has_text_frame:
                put(ph, '')
        return new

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
