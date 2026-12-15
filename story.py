"""Source-aware slide planner, visible text checks and reading order for rehearsal."""
import math, re, unicodedata, shutil
from core import dump,read
from office import require,open_deck
from binding import numbers
def catalog(inventories,work):
    groups=[]
    for entry in inventories:
        inv=entry.get('inventory')
        if not inv:continue
        W,H=inv['slide_width'],inv['slide_height']
        for i,master in enumerate(inv['masters']):
            for j,layout in enumerate(master):
                frames=[]
                for o in layout['slots']:
                    if None in o['box'] or any(key in o['type'] for key in ('DATE','FOOTER','SLIDE_NUMBER','HEADER')):continue
                    x,y,w,h=[round(v/axis,4) for v,axis in zip(o['box'],[W,H,W,H])]
                    frames.append(dict(idx=o['idx'],name=o['name'],kind=o['type'],rect=[x,y,w,h],area=round(w*h,3),aspect=round(w*W/(h*H),2) if h else None))
                slots=sorted([o for o in frames if 'TITLE' not in o['kind'] and o['area']>.04],key=lambda f:-f['area'])
                groups.append(dict(source=entry['path'],master=i,layout_index=j,layout=layout['name'],frames=frames,large_slots=[f['idx'] for f in slots],suggested_use='comparison' if len(slots)>1 else 'one visual or text' if slots else 'title or transition'))
    dump(work/'layout_choices.json',groups)
def fit(slide,spec,template):
    if template:return []
    # Bounded estimate only for generated default layouts. Preserve explicit sizes.
    from pptx.util import Pt
    report=[]
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text:continue
        is_body=sh.name.startswith('EvidenceBody-')
        is_title=sh.name=='Title-fallback' or (slide.shapes.title is not None and sh.shape_id==slide.shapes.title.shape_id)
        if not (is_title or is_body):continue
        if is_title and 'title_pt' in spec or is_body and ('key_pt' in spec or 'body_pt' in spec):continue
        paragraphs=sh.text_frame.paragraphs
        if any(p.font.size is None for p in paragraphs):continue
        def width(txt):
            return sum(1.02 if unicodedata.east_asian_width(c) in 'WF' else .32 if c.isspace() else .59 for c in txt)
        W=sh.width/12700;H=sh.height/12700
        initial=[p.font.size.pt for p in paragraphs]
        for shrink in range(7):
            sizes=[max(min(size,20 if is_title else 16),size-shrink) for size in initial]
            height=0
            for p,sz in zip(paragraphs,sizes):
                lines=1;used=0
                for token in re.findall(r'[a-zA-Z0-9_.-]+|.',p.text):
                    w=width(token)*sz
                    if used and used+w>W*.95:lines+=1;used=0
                    used+=w
                height+=lines*sz*1.22
            height+=max(len(paragraphs)-1,0)*9
            if height<=H:break
        if shrink:
            for p,sz in zip(paragraphs,sizes):p.font.size=Pt(sz)
        report.append(dict(id=sh.shape_id,name=sh.name,before_pt=initial,after_pt=sizes,estimated_height_pt=round(height,2),available_pt=round(H,2),inspect=height>H))
    return report
def inside(b,slot):
    x,y,w,h=b;u,v,p,q=slot
    return x>=u-5 and y>=v-5 and x+w<=u+p+5 and y+h<=v+q+5
def placement(ir,path,out):
    if ir['mode']=='edit':
        dump(out/'placement.json',dict(mode='preserved original',pages=[]));return
    d=read(out/'template_report.json')
    prs=open_deck(path);pages=[];errors=[]
    for i,(s,plan,sl) in enumerate(zip(ir['slides'],d['pages'],prs.slides),1):
        boxes={o.placeholder_format.idx:[o.left,o.top,o.width,o.height] for o in sl.slide_layout.placeholders}
        slots={};audit=[]
        for obj in sl.shapes:
            if not obj.is_placeholder:continue
            idx=obj.placeholder_format.idx
            box=[obj.left,obj.top,obj.width,obj.height];target=boxes.get(idx)
            if idx in slots:errors.append([i,idx,'two objects occupy the same placeholder'])
            slots[idx]=obj.name
            if not target or None in box+target:state='inherited size unknown'
            else:state='inside' if inside(box,target) else 'check offset'
            audit.append(dict(idx=idx,name=obj.name,box=box,slot=target,status=state))
        if 'body_idx' in s and plan['body_slot']!=s['body_idx']:errors.append([i,'wrong body slot'])
        for v,o in zip(s.get('visuals',[]),plan['objects']):
            if v.get('idx') is not None and slots.get(v['idx'])!=o['name']:errors.append([i,'wrong visual slot',o['name']])
        pages.append(dict(page=i,master=plan['master'],layout=plan['layout'],objects=audit,fit=plan.get('text_fit',[])))
    dump(out/'placement.json',dict(pages=pages,issues=errors))
    require(not errors,'slot conflict '+str(errors[:5]))
def claims(ir,inv,out):
    ev={e['id']:e for e in ir['evidence']};pages=[];errors=[]
    editing=ir['mode']=='edit'
    tr=[] if editing else read(out/'template_report.json')['pages']
    script=['# '+ir.get('title','Presentation'),'']
    audience=ir.get('audience') or {}
    if isinstance(audience,dict):script.append(' · '.join(filter(None,[audience.get('role'),audience.get('goal')])))
    else:script.append(str(audience))
    for i,pg in enumerate(inv['slides'],1):
        edits=[e for e in ir.get('edits',[]) if e['slide']==i]
        s={} if editing else ir['slides'][i-1]
        refs=list(dict.fromkeys(k for e in edits for k in e['evidence_ids'])) if editing else tr[i-1]['refs']
        source_nums={k:numbers(ev[k]['quote']) for k in refs}
        marks=[];check=[]
        for sh in pg['shapes']:
            if sh['name']=='Page' or sh['name'].startswith('EvidenceMap-'):continue
            for value in numbers(sh['text']):
                candidates=[k for k in refs if value in source_nums[k]]
                marks.append(dict(shape=sh['id'],text=sh['text'][:125],value=value,possible_refs=candidates))
                if not candidates:check.append([sh['id'],value])
        fields={k:s.get(k,'') for k in ['title','key_message','notes','transition']}
        fields['bullets']=' '.join(b if isinstance(b,str) else b['text'] for b in s.get('bullets',[]))
        for anchor in s.get('number_claims',[]):
            k=anchor['evidence_id'];frag=anchor['quote'];v=anchor['value'];field=anchor['field']
            if k not in refs or not frag.strip() or frag not in ev[k]['quote'] or v not in numbers(frag) or v not in numbers(fields[field]) or v not in source_nums[k]:
                errors.append([i,field,v,'wrong number or source'])
        title=s.get('title') or next((o['text'] for o in pg['shapes'] if o['text']),'')
        pages.append(dict(page=i,title=title,marks=marks,unmatched_review=check,refs=refs,verified_bindings=s.get('number_claims',[])))
        script+=['',f"## {i:02}   "+' '.join(title.split()),s.get('key_message',''),s.get('notes',pg['notes'])]
        if s.get('transition'):script.append('→ '+s['transition'])
        if s.get('cue'):script.append(s['cue'])
        for k in refs:
            e=ev[k];script.append('- '+k+' · '+e['source_id']+' · '+', '.join(a+'='+str(b) for a,b in e['locator'].items())+' · '+' '.join(e['quote'].split())[:180])
    dump(out/'claim_review.json',dict(pages=pages,errors=errors,scope='Number matches are candidates only. Inspect units, signs, dates, page references, groups and interpretation.'))
    (out/'story.md').write_text('\n\n'.join(s.replace('<','‹').replace('>','›') for s in script if s),encoding='utf8')
    require(not errors,'claim binding fails '+str(errors[:6]))
def rendered(pdf,inv,out):
    """Compare rendered page words to their source object area, preserving signs and decimals."""
    if not shutil.which('pdftotext'):
        dump(out/'rendered_text.json',dict(status='not checked'));return
    from render import run
    from lxml import etree
    try:
        raw=run(['pdftotext','-bbox','-enc','UTF-8',str(pdf),'-'],45)
        root=etree.fromstring(raw,etree.XMLParser(resolve_entities=False,load_dtd=False,no_network=True))
        data=[]
        for i,page in enumerate(root.xpath('//*[local-name()="page"]')):
            w,h=float(page.get('width')),float(page.get('height'))
            words=[(float(o.get('xMin')),float(o.get('yMin')),float(o.get('xMax')),float(o.get('yMax')),o.text or '') for o in page.xpath('.//*[local-name()="word"]')]
            flags=[]
            for obj in inv['slides'][i]['shapes']:
                if not obj['text'] or None in obj['box']:continue
                x,y,u,v=[t*n/k for t,n,k in zip(obj['box'],[w,h,w,h],[inv['slide_width'],inv['slide_height']]*2)]
                local=' '.join(t for a,b,c,d,t in words if x-3<=(a+c)/2<=x+u+3 and y-3<=(b+d)/2<=y+v+3)
                values=numbers(local)
                for val in numbers(obj['text']):
                    if val not in values:flags.append(dict(id=obj['id'],value=val,reason='check numeric glyphs, sign or overflow'))
            data.append(dict(page=i+1,words=len(words),check=flags,outside=[t for a,b,c,d,t in words if min(a,b)<-2 or c>w+2 or d>h+2]))
        dump(out/'rendered_text.json',dict(status='review',pages=data))
    except Exception as exc:dump(out/'rendered_text.json',dict(status='unavailable',reason=str(exc)[:160]))
