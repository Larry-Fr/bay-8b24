"""Advisory checks against actual input pages. A match is not scientific validation."""
import re,shutil,unicodedata
from pathlib import Path
from proof import run, pdf_pages

def layout_pages(path,wanted=None):
    """One-based physical pages. Try alternative readers on missing or failed pages."""
    numbers=set(wanted or [])
    out,methods={},[]
    for method in ('pdftotext','pypdf','pdfplumber'):
        try:
            if method=='pdftotext':
                if not shutil.which(method): continue
                raw=run([method,'-layout','-enc','UTF-8',path,'-']).split('\f')
                if raw and not raw[-1].strip(): raw.pop()
                lines={i:s for i,s in enumerate(raw,1) if not numbers or i in numbers}
            elif method=='pypdf':
                from pypdf import PdfReader
                lines={i:p.extract_text(extraction_mode='layout') for i,p in enumerate(PdfReader(str(path)).pages,1)
                       if not numbers or i in numbers-out.keys()}
            else:
                import pdfplumber
                with pdfplumber.open(str(path)) as doc:
                    lines={i:p.extract_text(layout=True) for i,p in enumerate(doc.pages,1)
                           if not numbers or i in numbers-out.keys()}
            found={i:t for i,t in lines.items() if t and t.strip()}
            if found:
                methods.append(method)
                out.update(found)
                if not numbers or numbers<=out.keys(): break
        except Exception: continue
    return out,'+'.join(methods) or 'unavailable'

def supplement(f,pages,item,work,index):
    text='\n'.join(pages).strip()
    if not text:
        ocr='OCR engine detected, output unverified' if shutil.which('tesseract') else 'OCR not detected on PATH'
        item['text_status']='No extractable text. '+ocr
        return
    item['text_status']='Text extracted. Verify sparse pages, equations and merged headings.'
    wanted=[i for i,t in enumerate(pages,1) if re.search(r'Table\s*\d|表\s*\d|ablation|消融',t,re.I)
            or len(re.findall(r'\d+[.]\d+',t))>=4 or len(re.findall(r'\d+',t))>=22]
    if not wanted: return
    extra,method=layout_pages(f,wanted)
    item.update(layout_pages=sorted(extra),layout_method=method,layout_unavailable=sorted(set(wanted)-extra.keys()))
    if extra:
        p=work/f'layout-{index}.txt'
        p.write_text('\n'.join(f"\n=== {item['file']} | PDF page {i} ===\n{extra[i]}" for i in sorted(extra)),encoding='utf8')
        item['layout_file']=str(p)

def norm(v):
    return unicodedata.normalize('NFKC',str(v)).replace('−','-').casefold()

def contains(s,value):
    val=norm(value).strip()
    if re.fullmatch(r'[+-]?\d+(?:\.\d+)?%?',val):
        return any(num.endswith('%')==val.endswith('%') and float(num.rstrip('%'))==float(val.rstrip('%'))
                   for num in re.findall(r'[+-]?\d+(?:\.\d+)?%?',norm(s).replace(' %','%')))
    return val in norm(s)

def locate(text,m):
    """Check only explicit anchors. Avoid assigning a number from a neighboring row."""
    ref,row,col=(str(m.get(k) or '').strip() for k in ('ref','row','column'))
    value=m.get('value')
    if not text.strip(): return '来源页未能抽字或不存在'
    if ref and not re.search(re.escape(norm(ref)).replace(r'\ ',r'\s*')+r'(?!\d)',norm(text)):
        return '未找到图表号或引用'
    if value in (None,''): return
    lines=text.splitlines()
    if row:
        ids=[i for i,t in enumerate(lines) if re.search(r'(?<![a-z0-9])'+re.escape(norm(row))+r'(?![a-z0-9])',norm(t))]
        if not ids: return '未定位行名'
        hits=[i for i in ids if contains(lines[i],value)]
        if not hits: return '该行未见原值，回查列、条件和脚注'
        if col:
            if len(hits)!=1: return '行不唯一，请核验分组和列'
            i=hits[0]
            headers=[(t,k) for t in lines[max(0,i-12):i] for k in re.finditer(r'(?<!\w)'+re.escape(col)+r'(?!\w)',t,re.I)]
            if not headers: return '列名未定位'
            header,match=headers[-1]
            center=(match.start()+match.end())/2
            cells=list(re.finditer(r'\S+',lines[i]))
            if not cells: return '无可读单元格'
            cell=min(cells,key=lambda c:abs((c.start()+c.end())/2-center))
            if not contains(cell.group(),value): return '对应列未见原值，检查列位置或合并表头'
    elif not contains(text,value): return '来源页未见原值'
    if m.get('unit') and norm(m['unit']) not in norm(text): return '来源页单位待核'

def entries(rows):
    if not isinstance(rows,list): return
    for r in rows:
        if not isinstance(r,dict): continue
        if r.get('file') or r.get('value') is not None: yield r
        if isinstance(r.get('checks'),list):
            for c in r['checks']:
                if isinstance(c,dict): yield {**r,**c}

def crosscheck(marks,info,pages):
    slides={str(p['index']):p for p in info.get('slides',[])}
    warnings=[]
    for m in entries(marks):
        page=str(m.get('page',''))
        file=str(m.get('file','')).removeprefix('/input/')
        slide=str(m.get('slide',''))
        val=m.get('value')
        key=f"p{slide} {file} P{page} "+' '.join(str(m[k]) for k in ('ref','row','column','value','unit') if m.get(k)!=None)
        if m.get('kind')=='derived':
            if not m.get('calculation'): warnings.append(key+' 推算缺计算依据')
        elif not page.isdigit() or not file: warnings.append(key+' 请给出文件和物理页')
        else:
            why=locate(pages.get((file,int(page)),''),m)
            if why: warnings.append(key+' '+why)
        if val is None or m.get('slide') is None: continue
        p=slides.get(slide,{})
        values=[]
        for sh in p.get('shapes',[]):
            values.append(sh.get('text',''))
            values.extend(c for row in sh.get('table',[]) for c in row)
            for series in sh.get('chart',[]):
                if m.get('series'): continue
                for i,v in enumerate(series.get('values',[])):
                    labels=sh.get('categories',[])
                    if not m.get('category') or i<len(labels) and norm(labels[i])==norm(m['category']): values.append(v)
        if m.get('series'):
            values=[v for sh in p.get('shapes',[]) for s in sh.get('chart',[]) if norm(s.get('name'))==norm(m['series'])
                    for i,v in enumerate(s.get('values',[])) if not m.get('category') or
                    i<len(sh.get('categories',[])) and norm(sh['categories'][i])==norm(m['category'])]
        visual=any(contains(t,val) for t in values)
        talk=contains(p.get('notes',''),val)
        if m.get('target') in ('notes','both') and not talk: warnings.append(key+' 讲稿未见该值')
        if m.get('target')!='notes' and not visual: warnings.append(key+' 正文、表格或指定系列未见该值')
    return list(dict.fromkeys(warnings))

def audit_sources(folder,marks,info):
    wanted={}
    for m in entries(marks):
        file=str(m.get('file','')).removeprefix('/input/')
        if file and str(m.get('page','')).isdigit(): wanted.setdefault(file,set()).add(int(m['page']))
    pages={}
    for name,ids in wanted.items():
        try:
            path=(folder/name).resolve()
            if not path.is_relative_to(folder.resolve()) or not path.is_file(): continue
            if path.suffix.lower()=='.pdf':
                found,_=layout_pages(path,ids)
                if ids-found.keys():
                    for i,t in enumerate(pdf_pages(path),1):
                        if i in ids: found.setdefault(i,t)
            elif path.suffix.lower() in ('.txt','.md','.csv'): found={1:path.read_text('utf-8-sig')}
            else: continue
            pages.update({(name,i):s for i,s in found.items()})
        except Exception: continue
    return crosscheck(marks,info,pages)

def migration_review(records,draft):
    if not isinstance(records,list): return []
    seen=set()
    for r in records:
        if not isinstance(r,dict): continue
        old=r.get('old',r.get('old_slide',r.get('source_slide')))
        if old is None and records and not any(isinstance(x,dict) and {'old','old_slide','source_slide'}&x.keys() for x in records):
            return ['迁移记录采用自定义格式，请手动核对含隐藏页的原页去向']
        if r.get('reason') or r.get('change'):
            seen.update(int(i) for i in (old if isinstance(old,list) else [old]) if str(i).isdigit())
    missing=[s['index'] for s in draft.get('slides',[]) if s['index'] not in seen]
    return [f'旧稿 {missing} 未定位处置理由，含隐藏页，请核对迁移记录'] if missing else []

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
