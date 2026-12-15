"""Local source readers. Never run macros, formulae or external links."""
from functools import lru_cache
import re, subprocess, shutil, math
from pathlib import Path
from core import dump, inside, sha
from office import package, xml, ns, inventory, require, linked, cell_value, read_cell

@lru_cache(6)
def deck_info(p):
    return inventory(p)

@lru_cache(4)
def workbook(p):
    return package(p)

@lru_cache(4)
def paragraphs(p):
    tree=xml(package(p)['word/document.xml'])
    space='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    return [''.join(t.text or '' for t in par.iter(space+'t')) for par in tree.iter(space+'p')]

def enrich(entries,root,work):
    for e in entries:
        if 'sha256' not in e:continue
        p=inside(root,e['path'])
        try:
            if p.suffix.lower()=='.docx':
                e.update(paragraphs=[{'paragraph':i,'text':t} for i,t in enumerate(paragraphs(p),1) if t.strip()],status='body_text_including_tables_only')
            elif p.suffix.lower()=='.xlsx':
                book=workbook(p)
                sheets=[]
                for sh in xml(book['xl/workbook.xml']).findall('s:sheets/s:sheet',ns):
                    path=linked(book,'xl/workbook.xml',sh)
                    cells=xml(book[path]).findall('.//s:c',ns)
                    strings=[]
                    if 'xl/sharedStrings.xml' in book:
                        strings=[''.join(s.itertext()) for s in xml(book['xl/sharedStrings.xml']).findall('s:si',ns)]
                    def item(c):
                        v=strings[int(c.findtext('s:v',namespaces=ns))] if c.get('t')=='s' else cell_value(book,c)
                        return {'cell':c.get('r'),'value':v,'formula_cache_only':c.find('s:f',ns) is not None}
                    sheets.append({'sheet':sh.get('name'),'cell_count':len(cells),'truncated':len(cells)>1500,'cells':[item(c) for c in cells[:1500]]})
                e.update(sheets=sheets,status='xlsx_raw_values_no_recalculation')
        except Exception as exc:
            e.update(status='failed',error=str(exc))
    dump(work/'materials.json',entries)

@lru_cache(96)
def page_text(p,page,layout):
    args=['pdftotext']+(['-layout'] if layout else [])+['-enc','UTF-8','-f',str(page),'-l',str(page),str(p),'-']
    return subprocess.run(args,check=True,capture_output=True,timeout=35).stdout.decode('utf8','replace')

def evidence(e,p):
    loc=e['locator']
    norm=lambda v:''.join(str(v).split()).replace('\u00ad','')
    q=norm(e['quote']);require(q,'empty evidence quote')
    ext=p.suffix.lower()
    if e.get('basis')=='visual':
        require(ext in ('.pdf','.png','.jpeg','.jpg'),'unsupported visual evidence type')
        a,b,c,d=loc['region']
        require(0<=a<c<=1 and 0<=b<d<=1,'visual region must be fractions L T R B')
        if ext=='.pdf':
            require(type(loc.get('page')) is int and loc['page']>=1,'physical page required')
            if shutil.which('pdfinfo'):
                data=subprocess.run(['pdfinfo',str(p)],capture_output=True,timeout=20,check=True).stdout
                m=re.search(rb'Pages:\s*(\d+)',data)
                if m:require(loc['page']<=int(m[1]),'visual evidence outside source pages')
        return None
    if 'line_start' in loc:
        lines=p.read_text(encoding='utf-8-sig').splitlines()
        a=loc['line_start'];b=loc.get('line_end',a)
        require(1<=a<=b<=len(lines),'line range outside document')
        return q in norm(' '.join(lines[a-1:b]))
    if ext=='.docx':
        i=loc['paragraph'];rows=paragraphs(p)
        require(1<=i<=len(rows),'invalid document paragraph')
        return q in norm(rows[i-1])
    if ext=='.pdf':
        i=loc['page'];require(type(i) is int and i>0,'invalid page')
        return any(q in norm(page_text(p,i,layout)) for layout in [True,False])
    if ext=='.pptx':
        inv=deck_info(p);i=loc['slide'];require(1<=i<=len(inv['slides']),'invalid slide')
        pg=inv['slides'][i-1]
        if loc.get('notes'):return q in norm(pg['notes'])
        return any(q in norm(s['text']) and all(s[k]==loc[l] for k,l in [('id','shape_id'),('name','shape_name')] if l in loc) for s in pg['shapes'])
    if ext=='.xlsx':
        value=read_cell(workbook(p),loc['sheet'],loc['cell'])
        return value is not None and q==norm(value)
    raise ValueError('unsupported locator '+str(loc))

def brief(ir,case,root,case_file,out):
    """Capture a complete input fingerprint and the declared task constraints."""
    watched={p.relative_to(root).as_posix():sha(p) for p in sorted(root.rglob('*')) if p.is_file() and not p.is_symlink()}
    src={s['path']:s['id'] for s in ir['sources']}
    excluded={case_file.relative_to(root).as_posix(),case.get('task_file','task.md')}
    remaining=sorted(set(watched)-set(src)-excluded)
    spec=ir.get('brief',{})
    data=dict(files=watched,declared_sources=src,not_in_plan=remaining,brief=spec,output_contract=case.get('output_contract'))
    dump(out/'requirements.json',data)
    if ir['mode']=='edit':
        actual=len(deck_info(inside(root,next(k for k,v in src.items() if v==ir['edit_source_id'])))['slides'])
    else:actual=len(ir['slides'])
    limit=spec.get('slide_count',ir.get('slide_count'))
    if limit is not None:
        if type(limit) is int:limit={'min':limit,'max':limit}
        require(limit.get('min',1)<=actual<=limit.get('max',120),'slide count outside brief')
    if spec.get('require_template'):
        require(ir.get('template') or ir['mode']=='edit','declared template is missing')
    if 'duration_seconds' in spec and ir.get('duration_minutes') is not None:
        require(round(ir['duration_minutes']*60)==spec['duration_seconds'],'duration differs from brief')
    if 'audience' in spec and ir.get('audience'):
        require(spec['audience']==ir['audience'].get('role'),'audience differs from brief')
    if 'language' in spec and ir.get('language'):
        require(spec['language']==ir['language'],'language differs from brief')
    if ir['mode']!='edit' and 'duration_seconds' in spec and not ir.get('duration_minutes'):
        times=[s.get('duration_seconds') for s in ir['slides']]
        if all(type(t) is int for t in times):
            require(sum(times)<=spec['duration_seconds'],'slide times exceed brief')
    return data

def check_inputs(out,root):
    from core import read
    actual={p.relative_to(root).as_posix():sha(p) for p in sorted(root.rglob('*')) if p.is_file() and not p.is_symlink()}
    require(actual==read(out/'requirements.json')['files'],'inputs or brief changed since build')

def page_ledger(out,ir,inv,art):
    from core import read
    from importlib.metadata import version,PackageNotFoundError
    rows=[];versions={}
    for name in ('python-pptx','lxml','Pillow','xlsxwriter','jsonschema'):
        try:versions[name]=version(name)
        except PackageNotFoundError:versions[name]=None
    gen=ir['mode']!='edit'
    plan=read(out/'template_report.json')['pages'] if gen else []
    paths={s['id']:s['path'] for s in ir['sources']}
    ev={e['id']:dict(e,path=paths[e['source_id']]) for e in ir['evidence']}
    for i,pg in enumerate(inv['slides'],1):
        s=ir['slides'][i-1] if gen else {}
        edits=[] if gen else [e for e in ir['edits'] if e['slide']==i]
        refs=plan[i-1]['refs'] if gen else list(dict.fromkeys(k for e in edits for k in e['evidence_ids']))
        rows.append(dict(page=i,role=s.get('role','edited' if edits else 'retained'),claim=s.get('key_message') or s.get('title'),layout=pg['layout'],master=pg['master'],preview=art['previews'][i-1],notes=pg['notes'],evidence_ids=refs,edits=edits,source_slide=s.get('from_slide') if gen else {'source_id':ir['edit_source_id'],'slide':i},objects=[x['name'] for x in pg['shapes'] if x['text'] or any(k in x['kind'] for k in ('TABLE','CHART','PICTURE'))]))
    dump(out/'page_evidence.json',dict(pages=rows,evidence=ev,versions=versions,renderer=art['renderer'],unused_evidence=sorted(set(ev)-{k for r in rows for k in r['evidence_ids']})))
    art.update(page_evidence='page_evidence.json',requirements='requirements.json',layout_report='layout_report.json',workbook_check='workbook_check.json',plan='presentation_ir.json')
    return rows
