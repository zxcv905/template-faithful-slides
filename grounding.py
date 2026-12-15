"""Resolve exact quotations selected by the author. Never generates a claim or guessed locator."""
from pathlib import Path
import hashlib,json,csv,re,subprocess
def write(p,obj):
    p.write_text(json.dumps(obj,ensure_ascii=False,indent=2),encoding='utf8')
def need(ok,message):
    if not ok:raise ValueError(message)
def path_safe(root,key):
    base=root.resolve(strict=True)
    p=Path(key)
    need(not p.is_absolute() and not p.drive and '..' not in p.parts,'source path must be relative')
    p=(base/p).resolve(strict=True)
    need(p.is_relative_to(base) and p.is_file(),'outside source directory')
    return p
def segments(p,office):
    ext=p.suffix.lower()
    need(p.stat().st_size<100_000_000,'use explicit locator for large sources')
    if ext=='.pdf':
        raw=subprocess.run(['pdftotext','-layout','-enc','UTF-8',str(p),'-'],capture_output=True,timeout=35,check=True).stdout.decode('utf8','replace')
        for i,page in enumerate(raw.split('\f'),1):yield dict(page=i),page
    elif not office and ext in ('.csv','.tsv'):
        with p.open(encoding='utf-8-sig',newline='') as f:
            rows=csv.reader(f,delimiter='\t' if ext=='.tsv' else ',')
            header=next(rows,[])
            need(header and len(header)==len(set(header)),'missing or duplicate header')
            for i,row in enumerate(rows,2):
                if not row:continue
                need(len(row)==len(header),'ragged data row '+str(i))
                for k,v in zip(header,row):yield dict(row=i,column=k),v
    elif office and ext=='.pptx':
        from office import inventory
        for pg in inventory(p)['slides']:
            for obj in pg['shapes']:
                if obj['text']:yield dict(slide=pg['slide'],shape_id=obj['id']),obj['text']
            if pg['notes']:yield dict(slide=pg['slide'],notes=True),pg['notes']
    elif office and ext=='.docx':
        from support import paragraphs
        for i,v in enumerate(paragraphs(p),1):yield dict(paragraph=i),v
    elif ext in ('.md','.txt','.json','.rst','.tex','.csv','.tsv'):
        for i,line in enumerate(p.read_text(encoding='utf-8-sig').splitlines(),1):yield dict(line_start=i),line
    else:raise ValueError('use explicit locator for '+ext)
def compact(t):return ' '.join(t.split())
def match(q,v,loc):
    if 'row' in loc:return q==v
    q,v=compact(q),compact(v)
    # Match complete numeric tokens, keeping signs and decimals.
    prefix=r'(?<![0-9.+−-])' if q[0].isdigit() else ''
    suffix=r'(?![0-9]|[.][0-9])' if q[-1].isdigit() else ''
    return bool(re.search(prefix+re.escape(q)+suffix,v))
def resolve(ir,root,work,office=False):
    request=ir.pop('resolve_sources',False)
    if not request:return ir
    need(request is True,'resolve_sources must be boolean')
    report={'source_digests':{},'located':{},'unresolved':{}}
    sources={};used=set();cache={}
    for s in ir['sources']:
        k=s['id'];need(k not in sources,'duplicate source '+k)
        p=path_safe(root,s['path']);sources[k]=p
        h=hashlib.sha256()
        with p.open('rb') as f:
            for b in iter(lambda:f.read(1048576),b''):h.update(b)
        actual=h.hexdigest()
        need(s.get('sha256',actual)==actual,'source changed '+k)
        s['sha256']=report['source_digests'][k]=actual
    for row in ir['evidence']:
        key=row['id'];need(key not in used,'duplicate evidence id '+key);used.add(key)
        if row.get('locator')!='auto':continue
        p=sources[row['source_id']];q=row['quote']
        need(q.strip() and row.get('basis')!='visual','use a precise visual region or a real quotation')
        if p not in cache:cache[p]=list(segments(p,office))
        found=[loc for loc,v in cache[p] if match(q,v,loc)]
        if len(found)!=1:
            report['unresolved'][key]=dict(matches=len(found),candidates=found[:12])
            continue
        row['locator']=report['located'][key]=found[0]
        if 'row' in found[0]:row.setdefault('raw_value',q)
    write(work/'resolution.json',report)
    need(not report['unresolved'],'missing or ambiguous quotation. Inspect work/resolution.json and specify locators for '+', '.join(report['unresolved']))
    return ir
