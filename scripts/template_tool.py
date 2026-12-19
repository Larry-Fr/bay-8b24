#!/usr/bin/env python3
"""Read native templates and material, render a real deck and check its delivery."""
from __future__ import annotations

import argparse, hashlib, json, re, shutil, tempfile
from pathlib import Path
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE as Shape
from native import frame, furniture, usable, ROLES, free_box
from proof import compare, evidence_page, export_info, pdf_pages, render, sheet, workbook_check
from evidence import supplement, audit_sources, migration_review

def read(p):
    return json.loads(p.read_text(encoding='utf-8-sig'))

def write(p, obj):
    tmp = p.with_name(p.name+'.tmp')
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding='utf-8')
    tmp.replace(p)

def digest(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()

def contract(case):
    return next((case[k] for k in ('output_contract','result_schema','expected_output','contract')
                 if isinstance(case.get(k),(list,dict))), {})

def extract_contract_keys(case):
    schema = contract(case)
    if isinstance(schema,dict) and ('properties' in schema or isinstance(schema.get('required'), list)):
        return list(schema.get('required') or [])
    if isinstance(schema,dict):
        schema = schema.get('fields', [k for k in schema if k not in ('type','description','version')])
    return [f['name'] if isinstance(f,dict) else f for f in schema
            if isinstance(f,str) or isinstance(f,dict) and f.get('name') and f.get('required',True)]

def role_files(folder, case):
    decks = sorted(x for x in folder.rglob('*') if x.suffix.lower()=='.pptx' and not x.name.startswith(('~$','.')))
    def pick(keys):
        queue = [case]
        while queue:
            obj = queue.pop(0)
            if isinstance(obj,dict):
                for k,v in obj.items():
                    if k in keys:
                        name = v.get('path') if isinstance(v,dict) else v
                        if isinstance(name,str):
                            p = Path(name.removeprefix('/input/'))
                            for x in decks:
                                if (folder/p).resolve()==x.resolve(): return x
                    if isinstance(v,(dict,list)): queue.append(v)
            elif isinstance(obj,list): queue.extend(obj)
    t = pick(('template','template_path','target_template','template_pptx','master_template','style_pptx'))
    d = pick(('starting_deck','source_deck','initial_deck','draft_pptx','input_pptx'))
    t = t or next((x for x in decks if x!=d and re.search('template|master|theme|style|模板|版式', x.stem,re.I)),None)
    d = d or next((x for x in decks if x!=t and re.search('starting|draft|old|source|deck|旧稿|原稿',x.stem,re.I)),None)
    if not t and len(set(decks)-{d})==1: t = next(x for x in decks if x!=d)
    if not d and t and len(decks)==2: d = next(x for x in decks if x!=t)
    return t, d, [x.relative_to(folder).as_posix() for x in decks]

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

def inspect_pptx(path, assets=None):
    out = dict(path=str(path),valid=False,masters=[],themes=[],layouts=[],slides=[],fonts=[],distortions=[])
    try:
        doc = Presentation(str(path))
        out.update(width_pt=round(doc.slide_width.pt,1),height_pt=round(doc.slide_height.pt,1))
        lookup, fonts = {}, set()
        for mi,m in enumerate(doc.slide_masters):
            name = m._element.cSld.get('name') or m.part.partname.rsplit('/',1)[-1].split('.')[0]
            out['masters'].append(name)
            out['themes'].append(theme(m))
            for li,l in enumerate(m.slide_layouts):
                phs = []
                for ph in l.placeholders:
                    b = frame(ph)
                    phs.append(dict(idx=ph.placeholder_format.idx,type=ph.placeholder_format.type.name,
                                    left_pt=b[0],top_pt=b[1],width_pt=b[2],height_pt=b[3]))
                info = dict(master_index=mi,index=li,name=l.name,master=name,placeholders=phs)
                lookup[l.part] = info
                out['layouts'].append(info)
        for n,s in enumerate(doc.slides,1):
            l = lookup[s.slide_layout.part]
            title = s.shapes.title
            notes = s.notes_slide.notes_text_frame if s.has_notes_slide else None
            rows, media = [], []
            def walk(shapes, group=None):
                for sh in shapes:
                    row = shape_row(sh)
                    rows.append(row)
                    if group is not None: row['parent_group'] = group
                    if sh.shape_type==Shape.GROUP: walk(sh.shapes, sh.shape_id)
                    for k in ('latin','ea'):
                        if row.get(k): fonts.add(row[k])
                    if not sh._element.tag.endswith('}pic'): continue
                    row['picture'] = True
                    rid = sh._element.xpath('./p:blipFill/a:blip/@r:embed')
                    if rid and rid[0] not in s.part.rels:
                        row['missing_image'] = rid[0]
                        continue
                    try:
                        im = sh.image
                        name = f"p{n:02}-s{sh.shape_id}.{im.ext}"
                        if assets:
                            assets.mkdir(parents=True, exist_ok=True)
                            (assets/name).write_bytes(im.blob)
                            row['asset'] = str(assets/name)
                        media.append(name)
                        w,h = im.size
                        x,y = 1-sh.crop_left-sh.crop_right, 1-sh.crop_top-sh.crop_bottom
                        if group is None and min(w,h,x,y,sh.width,sh.height)>0:
                            drift = abs(sh.width/sh.height/(w*x/(h*y))-1)
                            if drift>.05: out['distortions'].append(dict(slide=n,media=name,distortion_pct=round(drift*100,1)))
                    except (AttributeError,ValueError,KeyError,OSError,TypeError) as e:
                        row['unreadable_picture'] = str(e)[:120]
            walk(s.shapes)
            out['slides'].append(dict(index=n,hidden=s._element.get('show') in ('0','false','off'),
                layout=l['name'],master=l['master'],master_index=l['master_index'],layout_index=l['index'],
                title=title.text if title is not None else '',title_y_pt=frame(title)[1] if title is not None else None,
                notes=notes.text if notes is not None else '',shapes=rows,media=media,
                table_count=sum('table' in r for r in rows)))
        for row,hint in zip(out['slides'],furniture(list(doc.slides),out['width_pt'],out['height_pt'])):
            boxes=[x['box'] for x in row['shapes'] if x.get('ph_type') in ('BODY','OBJECT','PICTURE','CHART','TABLE') and usable(x['box'])]
            hint['region']=free_box(boxes,[b for b in hint['reserved'] if usable(b)])
            row['sample_hints']=hint
        out['recommendations']=recommendations(out)
        out.update(valid=bool(out['layouts']),slide_count=len(out['slides']),
                   visible_slide_count=sum(not s['hidden'] for s in out['slides']),fonts=sorted(fonts))
    except Exception as e: out['error'] = str(e)
    return out

def materials(folder,work):
    items, images = [], []
    for f in sorted(folder.rglob('*')):
        ext = f.suffix.lower()
        if not f.is_file() or f.name in ('task.md','case.json'): continue
        name = f.relative_to(folder).as_posix()
        if ext in ('.png','.jpg','.jpeg','.tif','.svg','.webp'): images.append(name)
        if ext not in ('.txt','.md','.pdf'): continue
        item = dict(file=name,sha256=digest(f))
        items.append(item)
        try:
            pages = pdf_pages(f) if ext=='.pdf' else [f.read_text(encoding='utf-8-sig',errors='replace')]
            path = work/f'source-{len(items)}.txt'
            path.write_text('\n'.join(f'\n=== {name} | PDF page {j} ===\n{t}' for j,t in enumerate(pages,1)),encoding='utf-8')
            text = '\n'.join(pages)
            item.update(pages=len(pages),text_file=str(path),char_count=len(text.strip()),
                sparse_pages=[j for j,t in enumerate(pages,1) if len(t.strip())<35],
                scanned_or_empty=not text.strip(),
                refs=sorted(set(re.findall(r'(?:Fig(?:ure)?\.?|Table|[图表])\s*[A-Za-z]?\d+[a-z]?',text,re.I)))[:70])
            if ext=='.pdf': supplement(f,pages,item,work,len(items))
        except Exception as e: item['read_error'] = str(e)[:200]
    return items, images

def preview_source(tpl,info,stage):
    """Add missing layout examples to a disposable copy, sharing the same Office export."""
    visible = [s for s in info['slides'] if not s['hidden']]
    key = lambda s:(s['master_index'],s['layout_index'])
    shown = {key(s) for s in visible}
    labels = [f"Sample {s['index']}   M{key(s)[0]}/L{key(s)[1]}" for s in visible[:9]]
    if len(visible)>9: return tpl,labels,[]
    choices = sorted((l['index'],l['master_index']) for l in info['layouts']
                     if (l['master_index'],l['index']) not in shown)
    if not choices: return tpl,labels,[]
    doc,extra = Presentation(str(tpl)),[]
    for li,mi in choices[:12]:
        slide = doc.slides.add_slide(doc.slide_masters[mi].slide_layouts[li])
        extra.append(f'M{mi}/L{li}')
        for ph in slide.placeholders:
            if ph.has_text_frame and ph.placeholder_format.type.name not in ('CHART','TABLE','PICTURE','MEDIA_CLIP'):
                f = ph.placeholder_format
                ph.text = f'{f.type.name} [{f.idx}]'
    doc.save(stage/'layouts.pptx')
    return stage/'layouts.pptx',labels,extra

def inspect_cmd(folder,work,case):
    tpl, old, decks = role_files(folder,case)
    info = inspect_pptx(tpl) if tpl else None
    draft = inspect_pptx(old,work/'assets') if old else None
    sources, images = materials(folder,work)
    data = dict(case_id=case.get('case_id'),all_pptx=decks,required_contract_keys=extract_contract_keys(case),
                max_slides=case.get('max_slides',case.get('constraints',{}).get('max_slides')),sources=sources,
                available_images=images,template_info=info,starting_deck_baseline=draft)
    write(work/'inspect_report.json',data)
    print('Template:',tpl,' Draft:',old,' Required:',data['required_contract_keys'])
    for x in sources: print(x['file'],x.get('text_file',x.get('read_error')),x.get('text_status',''),'sparse:',x.get('sparse_pages'),'columns:',x.get('layout_file','-'),x.get('layout_pages',[]))
    if not info or not info['valid']:
        print('[WARN] Check target template and case paths:',decks,(info or {}).get('error'))
        return
    print('Canvas pt:',info['width_pt'],info['height_pt'],' Themes:',info['themes'][:3])
    for role,items in info['recommendations'].items():
        if items: print(role,[(x['master_index'],x['layout_index'],x['sample'],x['ph_idx']) for x in items[:3]],'(M,L,sample,idx)')
    for s in info['slides'][:9]:
        print(f"sample={s['index']} {s['layout']} master/layout={s['master_index']}/{s['layout_index']}",
              'hidden' if s['hidden'] else '', 'notes:',bool(s['notes']))
        print(' auto:',{k:v for k,v in s['sample_hints'].items() if k!='reserved'})
        for r in s['shapes'][:28]:
            if 'parent_group' in r: continue
            print(' id',r['shape_id'],'ph',r.get('ph_idx','-'),r['box'],r['name'],r.get('pt',''),r.get('text','')[:45])
    try:
        with tempfile.TemporaryDirectory(dir=work) as tmp:
            stage = Path(tmp)
            src,labels,extra = preview_source(tpl,info,stage)
            _,pngs,_ = render(src,stage,info['visible_slide_count']+len(extra),len(labels)+len(extra))
            if labels:
                sheet(pngs[:len(labels)],work/'template.jpg',labels)
                print('View',work/'template.jpg')
            if extra:
                slots = {f"M{x['master_index']}/L{x['index']}":'  '.join(
                    f"{p['type']}[{p['idx']}]" for p in x['placeholders']
                    if p['type'] not in ('DATE','FOOTER','SLIDE_NUMBER')) for x in info['layouts']}
                sheet(pngs[len(labels):],work/'layouts.jpg',[f'{key}   {slots[key][:55]}' for key in extra])
                print('Additional layouts:',work/'layouts.jpg','(M=master, L=layout, [idx]=placeholder)')
    except Exception as e: print('[WARN] Template preview unavailable:',str(e)[:240])

def safe(root,name,ext):
    if not isinstance(name,str): raise ValueError('File path must be a string')
    p = (root/name.removeprefix('/app/output/')).resolve()
    if not p.is_relative_to(root) or p.suffix.lower()!=ext: raise ValueError('Invalid output path: '+name)
    return p

def check_slides(info,template,case,errors,warnings):
    count = info.get('visible_slide_count',0)
    if not info['valid'] or not count:
        errors.append('PPTX 无效或无可见页 '+info.get('error',''))
        return
    constraints = {**case.get('constraints',{}),**case}
    for k,ok in [('max_slides',int.__le__),('min_slides',int.__ge__),('exact_visible_slides',int.__eq__)]:
        val = constraints.get(k)
        if str(val).isdigit() and not ok(count,int(val)): errors.append(f'页数超限或不符 {count}, {k}={val}')
    if template and template['valid']:
        if any(abs(template[k]-info[k])>1 for k in ('width_pt','height_pt')): errors.append('目标模板画布尺寸不符')
        for s in info['slides']:
            actual = info['themes'][s['master_index']]
            pair = [l for l in template['layouts'] if l['name']==s['layout'] and l['master']==s['master']]
            same_theme = actual in template['themes']
            used = next(l for l in info['layouts'] if (l['master_index'],l['index'])==(s['master_index'],s['layout_index']))
            same = [l for l in template['layouts'] if layout_key(l)==layout_key(used)]
            matches = any(actual==template['themes'][l['master_index']] for l in same)
            s['layout_theme_match'] = matches
            if not matches or not pair:
                warnings.append(f"p{s['index']} 核查版式、几何或主题差异 {s['master']} / {s['layout']}")
            if not same and not same_theme and actual.get('colors') and template['themes']:
                errors.append(f"p{s['index']} 版式几何和主题均不属于目标模板")
    for d in info['distortions']:
        errors.append(f"p{d['slide']} {d['media']} 扣除裁切后纵横比失真 {d['distortion_pct']}%")
    origins = {}
    for s in info['slides']:
        if s['hidden']: continue
        if not s['notes'].strip(): warnings.append(f"p{s['index']} 缺讲稿")
        if s['title_y_pt'] is not None:
            first = origins.setdefault((s['master_index'],s['layout_index']),s['title_y_pt'])
            if abs(first-s['title_y_pt'])>12: warnings.append(f"p{s['index']} 同版式标题位置改变")
        for x in s['shapes']:
            if x.get('workbook') in ('mismatch','review'):
                warnings.append(f"p{s['index']} {x['name']} 图表缓存与工作簿{'标签或数值不符' if x['workbook']=='mismatch' else '需人工核对'}")
        if any('unreadable_picture' in x for x in s['shapes']): warnings.append(f"p{s['index']} 存在未解析图片")
        if any('missing_image' in x for x in s['shapes']): errors.append(f"p{s['index']} 内嵌图片关系已断开")

def validate(case,r,errors,warnings):
    schema = contract(case)
    spec = schema if isinstance(schema,dict) else {}
    closed = spec.get('additionalProperties') is False
    required = set(extract_contract_keys(case))|{'case_id'}
    if not closed:
        required.update(('status','sources','change_records','uncertainty'))
        if r.get('status')=='partial': required.add('limits')
    else:
        extra = set(r)-set(spec.get('properties',{}))-set(spec.get('required',[]))
        if extra and 'patternProperties' not in spec: errors.append('封闭契约多余键 '+str(sorted(extra)))
    if required-set(r): errors.append('缺少必填键 '+', '.join(sorted(required-set(r))))
    if case.get('case_id') is not None and r.get('case_id')!=case['case_id']: errors.append('case_id 不符')
    status = spec.get('properties',{}).get('status',{})
    if isinstance(status,dict) and status.get('enum') and r.get('status') not in status['enum']: errors.append('status 不在契约枚举')
    if 'status' in r and (not isinstance(r['status'],str) or not r['status'].strip()): errors.append('status 为空或非法')
    if not closed:
        for k in ('evidence_map','template','rendering','deck'):
            if k not in r: warnings.append('核查对应信息是否使用案例别名: '+k)

def sync_allowed(case,result):
    """Avoid inserting generic keys into a closed or task-specific rendering schema."""
    if not isinstance(result.get('rendering',{}),dict): return False
    schema = contract(case)
    if not isinstance(schema,dict): return True
    fields = schema.get('properties',{})
    if schema.get('additionalProperties') is False and 'rendering' not in fields: return False
    rr = fields.get('rendering',{})
    return rr is True or (isinstance(rr,dict) and rr.get('type','object')=='object'
           and not any(k in rr for k in ('oneOf','anyOf','allOf','$ref','properties','additionalProperties')))

def publish(path, pdf, images, names, target, work, info, texts, warnings):
    # Atomically replace individual outputs only after ALL staged pages have been verified.
    trace = []
    for j,(s,p,text) in enumerate(zip((s for s in info['slides'] if not s['hidden']),names,texts),1):
        clean = lambda t: re.sub(r'\s+','',t).casefold()
        title = s['title']
        hit = clean(title) in clean(text) if title and text.strip() else None
        if hit is False: warnings.append(f"p{s['index']} PDF 未逐字提取到完整标题，请看图核对")
        proof = compare(s,text)
        if proof.get('missing_count'): warnings.append(f"p{s['index']} PDF 文字抽查，回看 {proof['missing_count']} 个片段")
        occupied = [x['ph_idx'] for x in s['shapes'] if 'ph_idx' in x and
                    (x.get('text','').strip() or x.get('table') or x.get('chart') or x.get('picture'))]
        trace.append(dict(slide=s['index'],pdf_page=j,png=p.relative_to(path).as_posix(),title=title,text_check=proof,
             filled_placeholders=occupied,master_index=s['master_index'],layout_index=s['layout_index'],
             png_sha256=digest(images[j-1]),table_cells=sum(len(row) for sh in s['shapes'] for row in sh.get('table',[])),
             master=s['master'],layout=s['layout'],layout_theme_match=s.get('layout_theme_match'),
             title_y_pt=s['title_y_pt'],title_text_found=hit,
             notes=bool(s['notes'].strip()),pictures=len(s['media']),tables=s['table_count'],
             chart_values=[sh['workbook'] for sh in s['shapes'] if 'workbook' in sh]))
    sheet(images,work/'contact.jpg')
    for src,dst in zip([pdf,*images],[target,*names]):
        dst.parent.mkdir(parents=True,exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=dst.parent,delete=False) as f:
            tmp = Path(f.name)
            with src.open('rb') as source: shutil.copyfileobj(source,f)
        tmp.replace(dst)
    return dict(renderer='LibreOffice + pdftoppm',pdf_path=target.relative_to(path).as_posix(),
        png_paths=[x['png'] for x in trace],page_counts=dict(pptx=len(trace),pdf=len(texts),png=len(images)),
        pdf_sha256=digest(target),page_checks=trace,**export_info(target))

def audit_cmd(folder,work,case,out,sync,review=False):
    errors, warnings, receipt = [], [], {}
    result = out/'result.json'
    try:
        r = read(result)
        if not isinstance(r,dict): raise ValueError('result must be an object')
    except (ValueError,OSError) as e:
        errors.append('result.json: '+str(e))
        r = {}
    validate(case,r,errors,warnings)
    tpl,old,_ = role_files(folder,case)
    template = inspect_pptx(tpl) if tpl else None
    if not template or not template['valid']: warnings.append('未能验证目标模板，检查模板路径与替代说明')
    spec = case.get('output_paths') or {}
    deck = r.get('deck') if isinstance(r.get('deck'),dict) else {}
    rnd = r.get('rendering') if isinstance(r.get('rendering'),dict) else {}
    info = {}
    try:
        default = next(iter(out.rglob('*.pptx')),out/'slides.pptx') if not (out/'slides.pptx').exists() else out/'slides.pptx'
        path = safe(out,spec.get('pptx') or spec.get('pptx_path') or deck.get('pptx_path') or str(default),'.pptx')
        info = inspect_pptx(path)
        check_slides(info,template,case,errors,warnings)
        visible = {s['index'] for s in info['slides'] if not s['hidden']}
        for key in ('evidence_map','change_records'):
            rows = r.get(key)
            if isinstance(rows,list) and all(isinstance(x,dict) and str(x.get('slide')).isdigit() for x in rows):
                missing = visible-{int(x['slide']) for x in rows}
                if missing: warnings.append(f'{key} 未逐页覆盖 {sorted(missing)}，核对分组或隐藏页编号')
        try:
            warnings.extend(audit_sources(folder,r.get('evidence_map'),info))
        except Exception as exc: warnings.append('来源定位未完成 '+str(exc)[:100])
        if old:
            original = inspect_pptx(old)
            warnings.extend(migration_review(r.get("migration"),original))
            for key,label in [('chart','图表'),('table','表格'),('media','图片')]:
                def used(doc):
                    return [s['index'] for s in doc['slides'] if not s['hidden'] and
                            (s.get(key) or any(key in x for x in s['shapes']))]
                pages = used(original)
                if pages and not used(info): warnings.append(f'旧稿 {pages} 的{label}未以原类型出现，请核对迁移说明')
        n = info.get('visible_slide_count',0)
        if n:
            dest = safe(out,spec.get('pdf') or spec.get('pdf_path') or rnd.get('pdf_path') or 'preview/preview.pdf','.pdf')
            pat = spec.get('png_pattern')
            declared = rnd.get('png_paths')
            if pat:
                getname = lambda j: (pat%j if '%' in pat else pat.format(j,page=j,i=j))
                files = [getname(j) for j in range(1,n+1)]
            else: files = spec.get('png_paths') or declared or [f'preview/slide-{j:02}.png' for j in range(1,n+1)]
            names = [safe(out,x,'.png') for x in files]
            if len(names)!=n or len(set(names))!=n: raise ValueError('PNG 声明数量或唯一性错误')
            for val,actual,ext in [(deck.get('pptx_path'),path,'.pptx'),(rnd.get('pdf_path'),dest,'.pdf')]:
                if val and safe(out,val,ext)!=actual: errors.append('声明路径与案例不符 '+str(val))
            if declared and [safe(out,x,'.png') for x in declared]!=names: errors.append('PNG 声明顺序或路径不符')
            try:
                with tempfile.TemporaryDirectory(dir=work) as tmp:
                    pdf, images, texts = render(path,Path(tmp),n)
                    receipt = publish(out,pdf,images,names,dest,work,info,texts,warnings)
                    receipt.update(pptx_sha256=digest(path),input_sha256={f.relative_to(folder).as_posix():digest(f)
                        for f in folder.rglob('*') if f.is_file() and not f.name.startswith('.')})
            except Exception as e:
                reason = '未完成本轮导出: '+str(e)[:280]
                if r.get('status')=='success': errors.append('status=success '+reason)
                else: warnings.append(reason)
            if receipt and not errors:
                if review:
                    try:
                        evidence_page(out,r,receipt)
                        receipt['review_path'] = 'review.html'
                    except (OSError,ValueError) as e: warnings.append('附加核对页无法写入 '+str(e))
                if sync:
                    if sync_allowed(case,r):
                        r['rendering'] = {**rnd,**receipt}
                        write(result,r)
                    else: warnings.append('自定义 rendering 未改写，按 audit_report.json 的 render 手动映射')
                print('PDF fonts:',receipt['pdf_fonts'] or 'unverified', ' | ',receipt['environment'])
                print('View',work/'contact.jpg', 'and page_checks for text, notes, charts and placeholders.')
    except (OSError,KeyError,IndexError,TypeError,ValueError) as e: errors.append(str(e))
    rep = dict(errors=errors,warnings=warnings,pptx=info,render=receipt,renderer_ok=bool(receipt))
    write(work/'audit_report.json',rep)
    for e in errors: print('[ERROR]',e)
    for w in warnings[:12]: print('[WARN]',w)
    print(f'AUDIT RESULT: {len(errors)} errors, {len(warnings)} warnings. Render:',receipt.get('page_counts','unverified'))
    return int(bool(errors))

def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='cmd',required=True)
    for name in ('inspect','audit'):
        sp = commands.add_parser(name)
        sp.add_argument('--input',type=Path,required=True)
        sp.add_argument('--work',type=Path,required=True)
    sp.add_argument('--output',type=Path,required=True)
    sp.add_argument('--sync',action='store_true',help='Merge actual export receipt into an open rendering object')
    sp.add_argument('--review',action='store_true',help='Write a local review.html with links to the actual pages')
    a = parser.parse_args()
    folder,work = a.input.resolve(),a.work.resolve()
    work.mkdir(parents=True,exist_ok=True)
    case = read(folder/'case.json') if (folder/'case.json').is_file() else {}
    if a.cmd=='inspect': return inspect_cmd(folder,work,case)
    return audit_cmd(folder,work,case,a.output.resolve(),a.sync,a.review)

if __name__=='__main__':
    raise SystemExit(main())
