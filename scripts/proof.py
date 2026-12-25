"""Portable, local-only slide review. No scripts, network calls or generated scientific claims."""
from __future__ import annotations
import html, json, os, platform, re, shutil, subprocess, unicodedata
import pptx
from PIL import Image, ImageDraw
from urllib.parse import quote
from io import BytesIO
from math import isclose
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
from native import ROLES, frame, usable

def workbook_check(chart):
    """Compare labels and values of simple one-sheet category charts to their workbook."""
    try:
        with ZipFile(BytesIO(chart.part.chart_workbook.xlsx_part.blob)) as z:
            book = ET.fromstring(z.read('xl/workbook.xml'))
            tabs = book.findall('./{*}sheets/{*}sheet')
            if len(tabs)!=1: return 'review'
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
            strings = [''.join(s.itertext()) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))] if 'xl/sharedStrings.xml' in z.namelist() else []
        cells = {}
        for c in sheet.iterfind('.//{*}c'):
            v = c.findtext('{*}v')
            if c.get('t')=='s': v = strings[int(v)]
            if c.get('t')=='inlineStr': v = ''.join(c.itertext())
            cells[c.get('r')] = v
        tested = 0
        for series in chart.series:
            for role in ('val','cat','tx'):
                node = series._element.xpath('./c:'+role+'/*[self::c:numRef or self::c:strRef]')
                if not node: return 'review'
                name,ref = node[0].findtext('{*}f').rsplit('!',1)
                match = re.fullmatch(r'([A-Z]+)(\d+)(?::\1(\d+))?',ref.replace('$',''))
                if not match or name.strip("'")!=tabs[0].get('name'): return 'review'
                col,start,end = match.groups()
                pts = node[0].findall('./*/{*}pt')
                if int(end or start)-int(start)+1!=len(pts): return 'review'
                for pt in pts:
                    cell = cells.get(col+str(int(start)+int(pt.get('idx'))))
                    value = pt.findtext('{*}v')
                    if cell is None or value is None: return 'review'
                    if node[0].tag.endswith('}numRef'):
                        if not isclose(float(cell),float(value),rel_tol=1e-10,abs_tol=1e-12): return 'mismatch'
                    elif cell!=value: return 'mismatch'
                    tested += 1
        return 'matched' if tested else 'review'
    except (AttributeError,IndexError,KeyError,ValueError,TypeError,BadZipFile,ET.ParseError,NotImplementedError):
        return 'review'

def normal(s):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',s)).replace('−','-').casefold()

def compare(slide, text):
    """Find candidate omissions in PDF text extraction, without certifying visual equivalence."""
    page = normal(text)
    if not page: return {'state':'unreadable','missing':[]}
    parts = []
    for sh in slide['shapes']:
        parts.extend(sh.get('text','').splitlines())
        parts.extend(cell for row in sh.get('table',[]) for cell in row)
    unique = list(dict.fromkeys(x.strip() for x in parts if x.strip()))
    def found(value):
        v = normal(value)
        if v not in page: return False
        if not re.search(r'\d',v): return True
        if re.fullmatch(r'[+-]?\d+(?:[.,]\d+)?%?',v):
            return bool(re.search(r'(?<![\d.,+%-])'+re.escape(v)+r'(?!\d|[.,]\d|%)',normal_spaces))
        return True
    normal_spaces = re.sub(r'\s+',' ',unicodedata.normalize('NFKC',text)).replace('−','-').replace(' %','%')
    missing = [x[:90] for x in unique if not found(x)]
    return dict(state='review' if missing else 'matched' if unique else 'no_text',
                checked=len(unique),missing=missing[:8],missing_count=len(missing))

def export_info(pdf):
    """Report observed resources only. A PDF font name does not prove glyph coverage."""
    env = {'python':platform.python_version(),'python-pptx':pptx.__version__}
    fonts = set()
    try:
        from pypdf import PdfReader
        reader = PdfReader(str(pdf))
        env['pdf_producer'] = (reader.metadata or {}).get('/Producer')
        for page in reader.pages:
            resources = page['/Resources']
            if '/Font' in resources:
                for ref in resources['/Font'].values():
                    font = ref.get_object()
                    name = font.get('/BaseFont') or font.get('/Name')
                    if not name and '/FontDescriptor' in font:
                        name = font['/FontDescriptor'].get('/FontName')
                    if name: fonts.add(str(name).lstrip('/').split('+')[-1])
    except Exception:
        fonts.clear()
    if not fonts and shutil.which('pdffonts'):
        try:
            fonts = {line.split()[0].split('+')[-1] for line in run(['pdffonts',pdf]).splitlines()[2:] if line.strip()}
        except (OSError,RuntimeError,subprocess.TimeoutExpired): pass
    return dict(environment=env,pdf_fonts=sorted(fonts) or None)

def evidence_page(out, result, receipt):
    """Read the public evidence_map, change_records and export receipts. Reuse actual PNG files."""
    def esc(value):
        if isinstance(value,(dict,list)): value = json.dumps(value,ensure_ascii=False)
        return html.escape(str(value))
    def src(s): return quote(s,safe='/.-_')
    def values(key,n):
        rows = result.get(key,[])
        if not isinstance(rows,list): return []
        return [d for d in rows if isinstance(d,dict) and str(d.get('slide'))==str(n)]
    checks = receipt['page_checks']
    nav = ''.join(f'<a href="#p{x["slide"]}">{x["slide"]:02}</a>' for x in checks)
    body = []
    for s in checks:
        i = s['slide']
        ev,changes = values('evidence_map',i),values('change_records',i)
        cards = []
        for row in ev:
            for k,label in [('claim','本页主张'),('source_loc','原文定位'),('conditions','口径与限制'),('calculation','计算依据')]:
                if row.get(k): cards.append(f'<h3>{label}</h3><p>{esc(row[k])}</p>')
        for row in changes:
            if row.get('change'):
                cards.append('<h3>迁移与偏差</h3><p>'+esc(row['change'])+' '+esc(row.get('reason',''))+'</p>')
        if not cards: cards.append('<p>请在原始结果中查阅本页的自定义记录。</p>')
        check = s['text_check']
        msg = {'unreadable':'无可提取文本','no_text':'无可比较文字','matched':'文字片段均可定位',
               'review':f"回查 {check.get('missing_count',0)} 个片段"}.get(check['state'],'待核')
        flag = '<p class="warn">'+esc(' · '.join(check['missing']))+'</p>' if check['missing'] else ''
        body.append(f'''<section id="p{i}"><div><small>SLIDE {i:02}　/　{esc(s["layout"])}</small>
<h2>{esc(s["title"])}</h2><a href="{src(s["png"])}"><img src="{src(s["png"])}" alt="第{i}页，点击放大" loading="lazy"></a>
<footer><a href="{src(receipt["pdf_path"])}#page={s["pdf_page"]}">PDF 第 {s["pdf_page"]} 页 ↗</a>
　原生表 {s["tables"]}　图片 {s["pictures"]}　备注{'有' if s["notes"] else '待补'}</footer></div>
<aside>{''.join(cards)}<h3>导出文字抽查</h3><p>{msg}</p>{flag}</aside></section>''')
    title = esc(result.get('case_id',''))
    doc = f'''<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>{title}（逐页核对）</title><style>
*{{box-sizing:border-box}}body{{margin:0;color:#162f43;background:#f5f6f4;font:16px/1.6 system-ui,sans-serif}}
main,nav{{max-width:1360px;margin:auto;padding:20px 4%}}header{{position:sticky;top:0;background:#123047;color:white}}
nav{{display:flex;gap:15px;align-items:center;overflow:auto;white-space:nowrap}}nav a{{color:#b7ede5}}nav b{{margin-right:auto}}
section{{display:grid;grid-template-columns:1.7fr 1fr;gap:4%;padding:40px 0;border-bottom:1px solid #bbc9cc;scroll-margin:68px}}
aside{{padding-top:26px}}h2{{font-size:23px;line-height:1.3;margin:8px 0 16px}}h3,small{{font-size:14px;color:#08655b;font-weight:700}}
h3{{margin:14px 0 2px}}p{{margin:0 0 9px;overflow-wrap:anywhere}}img{{display:block;width:100%;border:1px solid #cbd3d6}}
footer{{font-size:14px;margin:10px 0}}a{{color:#145f78;text-underline-offset:4px}}.warn{{color:#903a10}}
@media(max-width:860px){{section{{display:block}}aside{{padding:0}}}}@media print{{header{{position:static}}section{{break-inside:avoid}}}}
</style><header><nav><b>逐页核对　{title}</b>{nav}<a href="result.json">原始记录 ↗</a></nav></header>
<main>点击页面查看原图。文字抽查只比较可提取片段，无法证明科学解释、内容顺序或排版无误。{''.join(body)}</main></html>'''
    (out/'review.html').write_text(doc,encoding='utf-8')

def run(args, cwd=None, timeout=70):
    env = os.environ.copy()
    if cwd: env.update(TEMP=str(cwd),TMP=str(cwd))
    p = subprocess.run(list(map(str,args)),cwd=cwd,env=env,capture_output=True,timeout=timeout)
    if p.returncode: raise RuntimeError(f'{args[0]} rc={p.returncode}: '+p.stderr.decode(errors='replace')[-160:])
    return p.stdout.decode('utf-8',errors='replace')

def pdf_pages(path, rendered=False):
    if shutil.which('pdftotext'):
        try:
            vals = run(['pdftotext',*(['-raw'] if rendered else []),'-enc','UTF-8',path,'-']).split('\f')
            if vals and not vals[-1].strip(): vals.pop()
            if vals: return vals
        except (OSError,RuntimeError,subprocess.TimeoutExpired): pass
    try:
        import pymupdf
        with pymupdf.open(path) as doc: return [p.get_text() for p in doc]
    except ImportError:
        try:
            from pypdf import PdfReader
            return [p.extract_text() or '' for p in PdfReader(path).pages]
        except ImportError:
            import pdfplumber
            with pdfplumber.open(path) as doc: return [p.extract_text() or '' for p in doc.pages]

def sheet(paths, target, labels=None):
    # Small local proof for spotting page outliers. Open actual pages to read small labels.
    cols = min(3,len(paths))
    cells = []
    for p in paths:
        with Image.open(p) as im:
            im.thumbnail((450,300))
            cells.append(im.convert('RGB'))
    band = 22 if labels else 0
    height = max(im.height for im in cells)+8+band
    contact = Image.new('RGB',(458*cols,height*((len(cells)+cols-1)//cols)),'#ccd1d8')
    draw = ImageDraw.Draw(contact)
    for i,im in enumerate(cells):
        x,y = i%cols*458+4,i//cols*height+4
        if labels: draw.text((x+4,y+3),labels[i],fill='#132844')
        contact.paste(im,(x,y+band))
    contact.save(target,quality=88)

def render(deck, stage, count, sample=False):
    # A private profile prevents two jobs from handing work to the same office process.
    app = shutil.which('soffice') or shutil.which('libreoffice')
    if not app or not shutil.which('pdftoppm'): raise RuntimeError('Need LibreOffice and pdftoppm')
    shutil.copyfile(deck,stage/'deck.pptx')
    run([app,'-env:UserInstallation='+(stage/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir','.','deck.pptx'],stage,110)
    pdf = stage/'deck.pdf'
    if not pdf.exists(): raise RuntimeError('LibreOffice did not generate PDF')
    pages = pdf_pages(pdf, rendered=True)
    if len(pages)!=count: raise ValueError(f'Visible slides: {count}, PDF pages: {len(pages)}')
    limit = min(count,9) if sample is True else sample or count
    run(['pdftoppm','-png','-r','78' if sample else '145','-l',limit,'deck.pdf','page'],stage)
    images = sorted(stage.glob('page-*.png'),key=lambda p:int(p.stem.split('-')[-1]))
    if len(images)!=limit: raise ValueError('Wrong PNG count')
    for p in images:
        with Image.open(p) as im: im.verify()
    return pdf,images,pages

def layout_key(l):
    return [(p['idx'],p['type'],*(p[k] for k in ('left_pt','top_pt','width_pt','height_pt')))
            for p in l['placeholders']]

def theme(master):
    part = next((r.target_part for r in master.part.rels.values() if r.reltype.endswith('/theme')),None)
    if part is None: return {}
    root = ET.fromstring(part.blob)
    palette = {n.tag.split('}')[-1]:n[0].get('lastClr',n[0].get('val')) for n in root.find('.//{*}clrScheme') if len(n)}
    fonts = {}
    for family in ('majorFont','minorFont'):
        for f in root.findall('.//{*}'+family+'/*'):
            script = f.get('script',f.tag.split('}')[-1])
            if script in ('Hans','Hant','latin','ea') and f.get('typeface'):
                fonts[family+'.'+script] = f.get('typeface')
    return {'colors':palette,'fonts':fonts}

def recommendations(info):
    """Rank real slots within each master, without conflating layouts with identical names."""
    result={k:[] for k in ('cover','body','compare','figure','chart','conclusion')}
    for l in info['layouts']:
        sample=next((s for s in info['slides'] if not s['hidden'] and
                     (s['master_index'],s['layout_index'])==(l['master_index'],l['index'])),None)
        boxes={s['ph_idx']:s['box'] for s in sample['shapes'] if 'ph_idx' in s} if sample else {}
        ph=l['placeholders']
        types=[p['type'] for p in ph]
        title=any(t in ROLES['title'] for t in types)
        body=[p for p in ph if p['type'] in ROLES['body']]
        def box(p): return boxes.get(p['idx'],[p[k+'_pt'] for k in ('left','top','width','height')])
        def area(p):
            b=box(p)
            return b[2]*b[3] if usable(b) else 0
        body.sort(key=area,reverse=True)
        cover='CENTER_TITLE' in types or 'SUBTITLE' in types or (title and not body and 'CHART' not in types)
        for role in result:
            choices=[p for p in ph if p['type'] in ROLES.get(role,ROLES['body']) and area(p)]
            bonus=0
            if role=='cover':
                if not cover: continue
                choices=[p for p in ph if p['type'] in ROLES['title']]
                bonus=2 if 'SUBTITLE' in types else 1
            elif role=='compare':
                if len(body)<2 or area(body[1])<.4*area(body[0]): continue
                choices=body
            elif role=='figure' and not choices: choices=body
            elif role=='conclusion' and not choices and cover:
                choices=[p for p in ph if p['type'] in ROLES['title']]
            if not choices: continue
            p=max(choices,key=lambda p:(p['type']==role.upper(),area(p)))
            bonus+=3*int(p['type'] in ('CHART','PICTURE'))+int(bool(sample))
            score=bonus+area(p)/(info['width_pt']*info['height_pt'])
            result[role].append(dict(master_index=l['master_index'],layout_index=l['index'],name=l['name'],
                sample=sample['index'] if sample else None,ph_idx=p['idx'],type=p['type'],box=box(p),score=round(score,3)))
    for rows in result.values(): rows.sort(key=lambda x:-x['score'])
    return result

def shape_row(sh):
    row = dict(shape_id=sh.shape_id,name=sh.name,box=frame(sh))
    if sh.is_placeholder: row.update(ph_idx=sh.placeholder_format.idx,ph_type=sh.placeholder_format.type.name)
    if sh.has_text_frame:
        row['text'] = sh.text
        style = sh._element.xpath('.//a:rPr|.//a:defRPr')
        if style:
            f = style[0]
            if f.get('sz'): row['pt'] = int(f.get('sz'))/100
            row.update({k:v[0].get('typeface') for k in ('latin','ea') if (v:=f.xpath('a:'+k))})
    if sh.has_table:
        row['table'] = [[c.text for c in tr.cells] for tr in sh.table.rows]
        merges=[]
        for i,tr in enumerate(sh.table.rows):
            for j,c in enumerate(tr.cells):
                if getattr(c,'is_merge_origin',False) or getattr(c,'is_spanned',False):
                    merges.append(dict(row=i,col=j,origin=c.is_merge_origin,spanned=c.is_spanned,rows=c.span_height,cols=c.span_width))
        if merges: row['merges']=merges
    if sh.has_chart:
        try:
            row['workbook'] = workbook_check(sh.chart)
            row['chart'] = [dict(name=s.name,values=list(s.values)) for s in sh.chart.series]
            row['categories'] = [str(c.label) for c in sh.chart.plots[0].categories]
        except (AttributeError,KeyError,TypeError,ValueError,NotImplementedError):
            row['chart_review'] = 'Check the native chart and its workbook'
    return row

