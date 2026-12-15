"""Migrate source objects into real named template slots. Preserve complete images."""
from office import *
from deck import image,chart,table,TYPES
from core import dump
from functools import lru_cache
@lru_cache(4)
def source(path):return open_deck(path)
@lru_cache(4)
def chart_records(path):return chart_audit(path)
def locate(prs,s):
    i=s['slide'];require(1<=i<=len(prs.slides),'invalid source slide')
    return prs.slides[i-1]
def select(page,key):
    return one((s for s in page.shapes if s.shape_id==key),'unique source shape '+str(key))
def content(sh):
    return bool(sh.has_text_frame and sh.text.strip() or sh.has_table or sh.has_chart or sh._element.tag.endswith('}pic') or sh._element.tag.endswith('}grpSp'))
def plan(ir,paths,out):
    reports=[];problems=[];used={};seen={}
    for i,s in enumerate(ir['slides'],1):
        f=s.get('from_slide')
        if not f:continue
        sid=f['source_id'];prs=source(paths[sid]);pg=locate(prs,f)
        used.setdefault(sid,set()).add(f['slide'])
        ids=set();omissions=f.get('omit',{})
        require(len(set(f.get('body_ids',[])))==len(f.get('body_ids',[])) and f.get('title_id') not in f.get('body_ids',[]),'duplicate text mapping')
        if f.get('title_id') is not None:
            sh=select(pg,f['title_id']);s['title']=sh.text;ids.add(sh.shape_id)
        for idx in f.get('body_ids',[]):
            sh=select(pg,idx);require(sh.has_text_frame,'text target required')
            s.setdefault('bullets',[]).extend([p.text for p in sh.text_frame.paragraphs if p.text.strip()]);ids.add(idx)
        if f.get('copy_notes'):
            require(pg.has_notes_slide and pg.notes_slide.notes_text_frame is not None,'notes absent')
            s['notes']=pg.notes_slide.notes_text_frame.text
        elif pg.has_notes_slide and pg.notes_slide.notes_text_frame is not None and pg.notes_slide.notes_text_frame.text.strip():
            if not s.get('notes','').strip():s['notes']=pg.notes_slide.notes_text_frame.text;f['copy_notes']=True
            elif not f.get('notes_reason') and not s['notes'].startswith(pg.notes_slide.notes_text_frame.text):
                problems.append(f'page {i}: explain deliberate notes revision with notes_reason')
        for v in s.get('visuals',[]):
            if v['kind']=='source_object':
                objkey=(sid,f['slide'],v['shape_id'])
                if objkey in seen and not str(v.get('reuse_reason','')).strip():
                    problems.append(f'page {i}: explain reuse of {objkey} from page {seen[objkey]}')
                seen[objkey]=i
                v.update(source_id=sid,slide=f['slide']);select(pg,v['shape_id']);ids.add(v['shape_id'])
        require(all(isinstance(v,str) and v.strip() for v in omissions.values()),'record a reason for every omission')
        require(not ids.intersection(map(int,omissions)),'object listed as both transferred and omitted')
        residual=[sh.shape_id for sh in pg.shapes if content(sh) and sh.shape_id not in ids and not omissions.get(str(sh.shape_id))]
        if residual:problems.append(f'unaccounted objects on input page {f["slide"]}: {residual}')
        reports.append(dict(output_page=i,source=sid,source_page=f['slide'],transferred=sorted(ids),omissions=omissions,unresolved=residual))
    if ir.get('starting_deck'):used.setdefault(ir['starting_deck'],set())
    for sid,pages in used.items():
        total=len(source(paths[sid]).slides)
        for n in range(1,total+1):
            if n not in pages and not ir.get('omit_pages',{}).get(str(n)):problems.append(f'unaccounted page {sid} {n}')
    dump(out/'migration.json',dict(mappings=reports,issues=problems))
    return problems
def place(slide,box,v,paths):
    require(v['kind']=='source_object','unknown visual kind')
    src=paths[v['source_id']];sh=select(locate(source(src),v),v['shape_id'])
    if sh.has_chart:
        c=sh.chart;require(len(c.plots)==1 and c.chart_type in TYPES.values(),'unsupported chart family')
        require(not any(r.get('error') for r in chart_records(src) if r['slide']==v['slide']),'verify input chart and workbook first')
        require(not c._chartSpace.xpath('.//c:trendline|.//c:errBars|.//c:multiLvlStrRef'),'unsupported chart overlays or hierarchy')
        kind=next(k for k,m in TYPES.items() if m==c.chart_type)
        spec=dict(type=kind,unit=v['unit'],categories=[x.label for x in c.plots[0].categories],series=[dict(name=s.name,values=list(s.values)) for s in c.series],number_format=v.get('number_format','General'))
        if c.has_title and c.chart_title.has_text_frame:spec['chart_title']=c.chart_title.text_frame.text
        if kind!='pie' and c.value_axis.has_title and c.value_axis.axis_title.has_text_frame:
            original=c.value_axis.axis_title.text_frame.text
            require(not original or original==v['unit'] or v.get('unit_note'),'source axis unit differs; review original unit')
        spec['theme_colors']=True
        return chart(slide,box,spec)
    if sh.has_table:
        dst=table(slide,box,dict(rows=[[c.text for c in row.cells] for row in sh.table.rows],font_pt=v.get('font_pt',18)))
        for i,row in enumerate(sh.table.rows):
            for j,c in enumerate(row.cells):
                if c.is_merge_origin:
                    dst.table.cell(i,j).merge(dst.table.cell(i+c.span_height-1,j+c.span_width-1))
        return dst
    if sh._element.tag.endswith('}pic'):
        require(not any(abs(v)>.00001 for v in [sh.crop_top,sh.crop_left,sh.crop_right,sh.crop_bottom]) or v.get('restore_full_image'),'cropped source requires explicit restore_full_image decision')
        require(not sh.rotation,'rotated picture requires separate review')
        return image(slide,box,sh.image.blob)
    raise ValueError('unsupported source object; do not silently drop')

def fingerprint(sh):
    if sh.has_chart:
        c=sh.chart
        return dict(kind='chart',type=int(c.chart_type),categories=[x.label for x in c.plots[0].categories],
                    series=[dict(name=x.name,values=list(x.values)) for x in c.series])
    if sh.has_table:
        return dict(kind='table',cells=[[(c.text,c.span_height,c.span_width,c.is_spanned) for c in row.cells] for row in sh.table.rows])
    if sh._element.tag.endswith('}pic'):
        return dict(kind='image',sha256=digest(sh.image.blob))
    raise ValueError('unexpected object during fidelity check')

def theme_record(parts,master):
    master=master.lstrip('/')
    theme=one((p for p in rels(parts,master).values() if p.startswith('ppt/theme/')),'master theme')
    tree=xml(parts[theme])
    return dict(theme=theme,theme_name=tree.get('name'),sha256=digest(X.tostring(tree,method='c14n')),
        latin_fonts=tree.xpath('.//a:fontScheme/*/a:latin/@typeface',namespaces=ns),
        accents=tree.xpath('.//a:clrScheme/*/a:srgbClr/@val',namespaces=ns))

def after_render(out,ir,paths,path,art):
    from core import read
    report=read(out/'template_report.json')
    if not report.get('template'):return
    template=package(paths[report['template']]);actual=package(path)
    final=open_deck(path)
    rows=[];issues=[];themes={}
    def check(item,ok,**meta):
        checks.append(dict(item=item,ok=bool(ok),**meta))
        if not ok:issues.append([i,item])
    for i,(s,r,dst) in enumerate(zip(ir['slides'],report['pages'],final.slides),1):
        checks=[]
        master=str(dst.slide_layout.slide_master.part.partname)
        if master not in themes:
            themes[master]=dict(template=theme_record(template,master),output=theme_record(actual,master))
        check('theme',themes[master]['template']==themes[master]['output'])
        for k in [master,r['layout_part']]:
            part=k.lstrip('/')
            canon=lambda z:X.tostring(xml(z[part]),method='c14n')
            check('inherited '+part,canon(template)==canon(actual))
        f=s.get('from_slide')
        if f:
            prior=locate(source(paths[f['source_id']]),f)
            if f.get('title_id') is not None:
                title=dst.shapes.title
                if title is None:title=one((sh for sh in dst.shapes if sh.name=='Title-fallback'),'fallback title')
                check('title',title.text==select(prior,f['title_id']).text,source_id=f['title_id'],target_id=title.shape_id)
            for sid in f.get('body_ids',[]):
                old=[p.text for p in select(prior,sid).text_frame.paragraphs if p.text.strip()]
                body=one((sh for sh in dst.shapes if sh.name=='EvidenceBody-'+s['id']),'body shape')
                lines=[p.text for p in body.text_frame.paragraphs]
                check('body',any(lines[j:j+len(old)]==old for j in range(len(lines))),source_id=sid,target_id=body.shape_id)
            if f.get('copy_notes'):
                check('notes',dst.notes_slide.notes_text_frame.text.startswith(prior.notes_slide.notes_text_frame.text))
        for v,obj in zip(s.get('visuals',[]),r['objects']):
            new=select(dst,obj['target_id'])
            if v['kind']=='source_object':
                old=select(locate(source(paths[v['source_id']]),v),v['shape_id'])
                a=fingerprint(old);b=fingerprint(new)
                check(a['kind'],a==b,source_id=v['shape_id'],target_id=new.shape_id,original=a,delivered=b)
            x,y,w,h=obj['slot_box']
            ok=new.left>=x-2 and new.top>=y-2 and new.left+new.width<=x+w+2 and new.top+new.height<=y+h+2
            if obj['idx'] is not None:
                ok=ok and new.is_placeholder and new.placeholder_format.idx==obj['idx']
                ph=one((p for p in dst.slide_layout.placeholders if p.placeholder_format.idx==obj['idx']),'layout placeholder')
                if None not in (ph.left,ph.top,ph.width,ph.height):
                    ok=ok and new.left>=ph.left-2 and new.top>=ph.top-2 and new.left+new.width<=ph.left+ph.width+2 and new.top+new.height<=ph.top+ph.height+2
            check('slot',ok,idx=obj['idx'],bounds=obj['slot_box'],target_id=new.shape_id)
        rows.append(dict(page=i,master=master,layout=r['layout_part'],checks=checks,preview=art['previews'][i-1]))
    dump(out/'fidelity.json',dict(pages=rows,issues=issues,themes=themes))
    require(not issues,'template or content mismatch '+str(issues[:8]))
