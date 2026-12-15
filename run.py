import sys, argparse, time, datetime, json, shutil, subprocess, csv, math, re, zipfile, importlib.util
from pathlib import Path
sys.dont_write_bytecode=True
from core import dump,read,sha,inside,check,contract_schema,contract_errors,index_inputs,load_case
def skeleton(case): return {'case_id':case.get('case_id'),'parse':{'status':'ok','notes':[]},'case_status':'incomplete','artifact':{},'sources':[],'evidence':[],'verification':[],'change_log':[],'missing_information':[],'uncertainty':[],'errors':[]}
def emit(result,case,ir):
    schema=contract_schema(case.get('output_contract')); props=schema.get('properties',{}); reserved={'case_id','parse','case_status','artifact','evidence','verification','change_log','missing_information','uncertainty','errors','sources','slides','timing','layout'}
    for key,pointer in ir.get('result_bindings',{}).items():
        if key not in props or key in reserved:continue
        try:
            value=result
            for part in pointer.strip('/').split('/'):value=value[int(part)] if isinstance(value,list) and part.isdigit() else value[part.replace('~1','/').replace('~0','~')]
            result[key]=value
        except (KeyError,TypeError,IndexError):result['missing_information'].append({'field':key,'reason':'Unresolved result binding '+pointer})
    for key,value in ir.get('result_fields',{}).items():
        if key in props and key not in reserved:result[key]=value
    for key in schema.get('required',list(props)):
        if key not in result:result['missing_information'].append({'field':key,'reason':'No truthful result available'}) if not any(x.get('field')==key for x in result['missing_information']) else None
    if result['missing_information'] and result['case_status']=='complete':result['case_status']='incomplete'
    out={k:v for k,v in result.items() if k in props or k=='case_id'} if schema.get('additionalProperties') is False else result
    return out,contract_errors(schema,out)

def write_result(out,result,case,ir):
    result['verification']=[c for c in result['verification'] if c.get('check')!='output contract']
    projected,err=emit(result,case,ir)
    if err and result['case_status']=='complete':result['case_status']='incomplete'
    result['verification'].append(check('output contract',not err,err))
    projected,_=emit(result,case,ir)
    dump(out/'diagnostics.json',result);dump(out/'result.json',projected)
def probe():
    return dict(python=sys.version,modules={m:bool(importlib.util.find_spec(m)) for m in ('pptx','xlsxwriter','PIL','jsonschema','lxml')},tools={f:shutil.which(f) for f in ('pdftotext','pdftoppm','pdffonts','pdfinfo','libreoffice','soffice')})
def validate(ir,case,root,cfg):
    from office import require
    from support import evidence
    require(ir['case_id']==case['case_id'],'wrong case ID')
    require(ir['mode'] in cfg['modes'],'wrong task mode')
    require(re.fullmatch('[A-Za-z0-9_.\u4e00-\u9fff-]{1,95}',ir['output_stem']) and ir['output_stem'] not in ['.','..','original'],'unsafe output name')
    paths={s['id']:inside(root,s['path']) for s in ir['sources']}
    require(len(paths)==len(ir['sources']) and paths,'duplicate or missing source IDs')
    for s in ir['sources']:require(sha(paths[s['id']])==s['sha256'],'source changed '+s['id'])
    if cfg.get('require_template') and not ir.get('template'):
        require(case.get('synthetic') is True and ir.get('allow_default_template'),'template required')
    if ir['mode']!='edit' and not ir.get('template'):require(ir.get('allow_default_template') is True,'declare actual template or explicitly request default design')
    ev=set();manual=[]
    for e in ir['evidence']:
        require(e['id'] not in ev and e['claim'].strip(),'duplicate/empty claim')
        ev.add(e['id']);state=evidence(e,paths[e['source_id']])
        require(state is not False,'unmatched evidence '+e['id'])
        if state is None:manual.append(e['id'])
    require(ev,'no evidence supplied')
    return paths,ev,manual
def check_plan(ir,ev):
    from office import require
    def refs(ids,label):require(ids and set(ids)<=ev,'missing evidence '+str(label))
    if ir['mode']=='edit':
        require(0<len(ir['edits'])<=120,'edit count')
        for e in ir['edits']:refs(e.get('evidence_ids'),e.get('operation'))
        return
    slides=ir['slides'];require(0<len(slides)<=120 and len({s['id'] for s in slides})==len(slides),'duplicate slide IDs or invalid count')
    b=ir.get('slide_count',{})
    if isinstance(b,int):b={'min':b,'max':b}
    require(b.get('min',1)<=len(slides)<=b.get('max',120),'slide count outside brief')
    for s in slides:
        require(s.get('title','').strip() and s.get('notes','').strip(),'missing title or notes '+s['id'])
        rr=list(s.get('evidence_ids',[]))
        for b in s.get('bullets',[]):
            if isinstance(b,dict):rr+=b.get('evidence_ids',[])
        for v in s.get('visuals',[]):
            refs(v.get('evidence_ids'),v.get('kind'));rr+=v['evidence_ids']
        if rr or s['role'] not in ('title','section','thanks'):refs(rr,s['id'])
        if s.get('duration_seconds') is not None:
            require(type(s['duration_seconds']) is int and s['duration_seconds']>0,'positive integer page time required')
def snapshot(out):
    return {p.relative_to(out).as_posix():sha(p) for p in sorted(out.rglob('*')) if p.is_file() and p.name not in {'diagnostics.json','result.json','run_history.json','review.json','artifact_manifest.json','review_template.json'}}
def inspect_file(out,ir,path,required):
    from office import inventory,chart_audit,open_deck,require
    from render import pdf_check
    inv=inventory(path);prs=open_deck(path)
    failures=[];risks=[]
    require(inv['slides'],'empty presentation')
    for ch in inv['charts']:
        if 'error' in ch:failures.append(ch)
    w,h=inv['slide_width'],inv['slide_height']
    def check_bounds(pg,sh):
        x,y,a,b=sh['box']
        if None in sh['box']:risks.append([pg,'unknown inherited bounds',sh['name']])
        elif min(x,y)<-1500 or x+a>w+1500 or y+b>h+1500:risks.append([pg,'outside canvas',sh['name']])
    if ir['mode']!='edit':
        require(len(ir['slides'])==len(inv['slides']),'page count differs from plan')
        tr=read(out/'template_report.json')
        require(len(prs.slide_masters)==tr['master_count'] and [w,h]==tr['size'],'master or size changed')
    for i,pg in enumerate(inv['slides']):
        active=[s for s in pg['shapes'] if s['text'] or s['name'].startswith('Visual-') or 'CHART' in s['kind'] or 'PICTURE' in s['kind']]
        for j,a in enumerate(active):
            check_bounds(i+1,a)
            x,y,u,v=a['box']
            if None in a['box']:continue
            for b in active[j+1:]:
                if None in b['box']:continue
                l,t,m,n=b['box']
                dx=min(x+u,l+m)-max(x,l);dy=min(y+v,t+n)-max(y,t)
                if dx>25000 and dy>25000:risks.append([i+1,'overlap candidate',a['name'],b['name']])
        if ir['mode']!='edit':
            plan=ir['slides'][i];p=tr['pages'][i];sl=prs.slides[i]
            if pg['master']!=p['master'] or pg['layout']!=p['layout'] or str(sl.slide_layout.part.partname)!=p['layout_part']:failures.append([i+1,'wrong template chain'])
            if not any(a['text']==plan['title'] for a in active) or not pg['notes'].strip():failures.append([i+1,'title or notes missing'])
            for obj in p['objects']:
                if not any(x['name']==obj['name'] and x['idx']==obj['idx'] and x['id']==obj['target_id'] for x in pg['shapes']):failures.append([i+1,'missing object or slot',obj['name']])
            for sh in sl.shapes:
                if sh._element.tag.endswith('}pic') and any(abs(v)>.00001 for v in [sh.crop_top,sh.crop_left,sh.crop_bottom,sh.crop_right]):failures.append([i+1,'unexpected crop',sh.name])
    if required:
        dump(out/'deck_inventory.json',inv);dump(out/'workbook_check.json',inv['charts'])
        dump(out/'layout_report.json',{'risks':risks,'errors':failures,'pdf_text':pdf_check(path.with_suffix('.pdf'),inv)})
    require(not failures,str(failures)[:900])
    return inv
def handle(a,out,work,case,root,result,cfg):
    from office import require,inventory
    from support import enrich,brief,check_inputs,page_ledger
    import grounding,story
    if a.command=='prepare':
        extras=[{'path':p.relative_to(root).as_posix()} for p in sorted(root.rglob('*')) if p.is_file() and p.name!='case.json' and not p.is_symlink()]
        entries=index_inputs(dict(case,discovered=extras),root,work)
        enrich(entries,root,work)
        inventories=[]
        for s in entries:
            if s['path'].lower().endswith('.pptx'):
                try:inventories.append(dict(path=s['path'],inventory=inventory(inside(root,s['path']))))
                except Exception as e:inventories.append(dict(path=s['path'],error=str(e)))
        story.catalog(inventories,work)
        dump(work/'deck_inventories.json',inventories);dump(out/'probe.json',probe())
        dump(work/'seed.json',dict(case_id=case['case_id'],schema_version='3',brief={},sources=[dict(id='S'+str(j),path=s['path'],sha256=s['sha256']) for j,s in enumerate(entries,1) if s.get('sha256')],evidence=[],slides=[]))
        result['sources']=[{k:x[k] for k in ('path','status','sha256') if k in x} for x in entries]
        result['missing_information']=[{'field':'plan','reason':'inspect inputs and provide evidence-linked IR'}]
        write_result(out,result,case,{});return 0
    if a.command=='verify':
        ir=read(out/'presentation_ir.json')
        result.update(read(out/'build_record.json'))
        paths,ev,manual=validate(ir,case,root,cfg)
        check_inputs(out,root)
        require(snapshot(out)==read(out/'artifact_manifest.json'),'output changed since build; compare hashes and rebuild')
        inv=inspect_file(out,ir,out/result['artifact']['presentation'],False)
        r=read(a.review);ids=read(out/'review_template.json')
        require(r['manifest_sha256']==sha(out/'artifact_manifest.json')==ids['manifest_sha256'],'review refers to a different build')
        require([x['id'] for x in ids['pages']]==list(range(1,len(inv['slides'])+1)) and {x['id'] for x in ids['claims']}==ev,'review template coverage mismatch')
        require(r['coverage']=='pass' and not r.get('blocking_issues'),'incomplete coverage')
        for cat in ('pages','claims'):
            require(len(r[cat])==len(ids[cat]) and {a['id'] for a in r[cat]}=={a['id'] for a in ids[cat]} and all(x.get('pass') is True and x.get('note','').strip() for x in r[cat]),'native review missing '+cat)
        for f in ir.get('brief',{}).get('required_files',[]):
            require(f in snapshot(out) and inside(out,f).stat().st_size>0,'required deliverable missing '+f)
        require(not any(q.get('blocking',True) for q in ir.get('uncertainty',[])),'blocking uncertainty')
        dump(out/'review.json',r)
        result['verification']+=[check('saved artifacts agree with build',True),check('Agent semantic, visual and coverage review',True)]
        result['case_status']='complete'
        write_result(out,result,case,ir);return 0 if result['case_status']=='complete' else 1
    import special,deck
    from render import render
    require(not (out/'artifact_manifest.json').exists(),'use fresh output directory for rebuild')
    ir=grounding.resolve(read(a.ir),root,work,office=True);ir.setdefault('output_stem','deck')
    # Migration and time allocation resolve into the editable plan. Keep the author's original for repairs.
    dump(out/'author_plan.json',ir)
    paths,ev,manual=validate(ir,case,root,cfg)
    reqs=brief(ir,case,root,Path(a.case).resolve(),out)
    result.update(sources=ir['sources'],evidence=ir['evidence'],uncertainty=ir.get('uncertainty',[]))
    result['verification']=[check('source digests and locators',True,{'visual_confirmation_needed':manual})]
    from binding import audit
    audit(ir,out,cfg['task'].startswith('06'))
    issues=special.plan(ir,paths,out)
    require(not issues,'; '.join(issues))
    check_plan(ir,ev);dump(out/'presentation_ir.json',ir)
    if ir['mode']=='edit':path,changes=special.edit(ir,paths,out)
    else:path,changes=deck.generate(ir,paths,out,work,special)
    result.update(change_log=changes,artifact={'presentation':path.name,'speaker_notes':'embedded in presentation'})
    import copy
    write_result(out,copy.deepcopy(result),case,ir)
    inv=inventory(path);result['slides']=[dict(slide=p['slide'],layout=p['layout'],notes=p['notes'],objects=p['shapes']) for p in inv['slides']]
    result['artifact']['author_plan']='author_plan.json'
    story.placement(ir,path,out)
    story.claims(ir,inv,out)
    result['artifact'].update(placement='placement.json',story='story.md',claim_review='claim_review.json')
    if a.command=='preflight':
        inspect_file(out,ir,path,False)
        result['verification'].append(check('preflight only, rendering not checked',None))
        write_result(out,result,case,ir)
        return 0
    result['artifact'].update(render(path,work,len(inv['slides'])))
    result['artifact']['preview']=result['artifact']['previews'][0]
    if ir['mode']=='edit':
        result['artifact']['before']=render(out/'original.pptx',work,len(inv['slides']))
    if hasattr(special,'after_render'):special.after_render(out,ir,paths,path,result['artifact'])
    for key in ('paper_map','questions','timing','edit_audit','migration','template_report','point_audit','page_diff','rehearsal','fidelity'):
        if (out/(key+'.json')).is_file():
            result['artifact'][key]=key+'.json'
            if key=='timing':result[key]=read(out/(key+'.json'))
    if (out/'speaker.md').exists():result['artifact']['speaker_script']='speaker.md'
    inspect_file(out,ir,path,True)
    story.rendered(path.with_suffix('.pdf'),inv,out)
    result['artifact']['rendered_text']='rendered_text.json'
    rows=page_ledger(out,ir,inv,result['artifact'])
    for record,row in zip(result['slides'],rows):
        record.update({k:row[k] for k in ['role','claim','evidence_ids','preview','source_slide']})
    result['verification']+=[check('reopened PPTX, template, charts, notes and rendering',True)]
    dump(out/'build_record.json',result);dump(out/'artifact_manifest.json',snapshot(out))
    todo={'manifest_sha256':sha(out/'artifact_manifest.json'),'coverage':'pending','blocking_issues':[],'brief_to_check':reqs['brief'],'files_outside_plan':reqs['not_in_plan'],'visual_evidence':manual}
    for k,keys in [('pages',range(1,len(inv['slides'])+1)),('claims',sorted(ev))]:
        todo[k]=[dict(id=e,**{'pass':False},note='') for e in keys]
    dump(out/'review_template.json',todo)
    result['verification'].append(check('native visual/semantic review',None,'inspect each preview, review_template.json'))
    write_result(out,result,case,ir);return 0
def main():
    p=argparse.ArgumentParser()
    p.add_argument('command',choices=['probe','prepare','preflight','build','verify'])
    for key,value in dict(case='/input/case.json',work='/app/work',out='/app/output',ir='/app/work/presentation_ir.json',review='/app/work/review.json').items():p.add_argument('--'+key,default=value)
    a=p.parse_args();start=time.perf_counter();out=Path(a.out).resolve();work=Path(a.work).resolve()
    root=Path(a.case).resolve().parent
    if a.command=='preflight':
        import tempfile
        if work==root or root in work.parents or work in root.parents:raise ValueError('keep work separate from input')
        work.mkdir(exist_ok=True,parents=True)
        out=Path(tempfile.mkdtemp(prefix='preflight-',dir=work))
        print('Preflight files:',out)
    if out==work or any(x==root or root in x.parents or x in root.parents for x in (out,work)) or work.is_relative_to(out) or (out.is_relative_to(work) and a.command!='preflight'):raise ValueError('separate input, work, output paths')
    out.mkdir(exist_ok=True,parents=True);work.mkdir(exist_ok=True,parents=True)
    if a.command!='verify' and (out/'artifact_manifest.json').exists():raise SystemExit('Previous build preserved. Use another --out folder.')
    if a.command=='probe':dump(out/'probe.json',probe());return 0
    case={};result=skeleton(case)
    try:
        case,root,task=load_case(a.case);result=skeleton(case)
        code=handle(a,out,work,case,root,result,read(Path(__file__).with_name('skill_config.json')))
    except Exception as e:
        code=2;result['case_status']='blocked' if isinstance(e,(KeyError,ValueError)) else 'failed'
        if not case:result['parse']['status']='failed'
        result['errors'].append(dict(type=type(e).__name__,message=str(e)))
        if isinstance(e,FileNotFoundError):result['missing_information'].append({'field':'file_or_tool','reason':str(e)})
        try:write_result(out,result,case,{})
        except Exception:dump(out/'diagnostics.json',result);dump(out/'result.json',result)
    log=dict(command=a.command,seconds=round(time.perf_counter()-start,3),status=result['case_status'],exit_code=code,errors=result['errors'])
    history=out/'run_history.json';dump(history,(read(history) if history.is_file() else [])+[log])
    print(json.dumps(log,ensure_ascii=False));return code
if __name__=='__main__':raise SystemExit(main())
