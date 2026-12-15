#!/usr/bin/env python3
"""Offline evidence-to-PPTX Agent handoff; deterministic rendering and bounded OOXML edits."""
import argparse, datetime, importlib, json, re, shutil, sys, time
from pathlib import Path
sys.dont_write_bytecode=True
from lib.core import dump,read,sha,check,probe,load_case,contract_schema,contract_errors,index_inputs,inside
from lib import ppt_engine as pe

def config(): return read(Path(__file__).resolve().parent/'skill_config.json')
def skeleton(case): return {'case_id':case.get('case_id'),'parse':{'status':'ok','notes':[]},'case_status':'incomplete','artifact':{},'sources':[],'evidence':[],'verification':[],'change_log':[],'missing_information':[],'uncertainty':[],'errors':[]}
def emit(result,case,ir):
    schema=contract_schema(case.get('output_contract')); props=schema.get('properties',{}); reserved={'case_id','parse','case_status','artifact','evidence','verification','change_log','missing_information','uncertainty','errors','sources','slides','timing','layout'}
    for key,pointer in ir.get('result_bindings',{}).items():
        if key not in props or key in reserved:continue
        try:
            value=result
            for part in pointer.strip('/').split('/'):value=value[part.replace('~1','/').replace('~0','~')]
            result[key]=value
        except (KeyError,TypeError):result['missing_information'].append({'field':key,'reason':'Unresolved result binding '+pointer})
    for key,value in ir.get('result_fields',{}).items():
        if key in props and key not in reserved:result[key]=value
    for key in schema.get('required',list(props)):
        if key not in result:result['missing_information'].append({'field':key,'reason':'No truthful result available'})
    if result['missing_information'] and result['case_status']=='complete':result['case_status']='incomplete'
    out={k:v for k,v in result.items() if k in props or k=='case_id'} if schema.get('additionalProperties') is False else result
    return out,contract_errors(schema,out)
def write_result(out,result,case,ir):
    emitted,errors=emit(result,case,ir);result['verification']=[c for c in result['verification'] if c.get('check')!='output contract']
    if errors:
        result['case_status']='incomplete';result['verification'].append(check('output contract',False,errors));emitted,_=emit(result,case,ir)
    else:result['verification'].append(check('output contract',True))
    dump(Path(out)/'diagnostics.json',result);dump(Path(out)/'result.json',emitted)
def evidence_in_shape(path,loc,quote):
    inv=pe.inventory(path); slides=[s for s in inv['slides'] if s['slide']==loc.get('slide')]
    if len(slides)!=1:return False
    for shape in slides[0]['shapes']:
        if loc.get('shape_name') is not None and shape['name']!=loc['shape_name']:continue
        if loc.get('shape_id') is not None and shape['id']!=loc['shape_id']:continue
        if ' '.join(quote.split()) in ' '.join(shape['text'].split()):return True
    return False
def audit(ir,root,case,cfg):
    checks=[];schema=read(Path(__file__).resolve().parent/'schema/presentation_ir.schema.json');structural=contract_errors(schema,ir);checks.append(check('IR schema',not structural,structural))
    if structural:return checks
    sources={s['id']:s for s in ir['sources']};checks.append(check('unique source IDs',len(sources)==len(ir['sources'])))
    for sid,s in sources.items():
        try:checks.append(check('source hash '+sid,s['sha256']==sha(inside(root,s['path']))))
        except Exception as e:checks.append(check('source hash '+sid,False,str(e)))
    ev={e['id']:e for e in ir['evidence']};checks.append(check('unique evidence IDs',len(ev)==len(ir['evidence'])))
    import subprocess
    for eid,e in ev.items():
        try:
            path=inside(root,sources[e['source_id']]['path']);loc=e['locator'];quote=e['quote'];ok=False
            if 'line_start' in loc:
                lines=path.read_text(encoding='utf-8-sig').splitlines();a=loc['line_start'];b=loc.get('line_end',a);fragment='\n'.join(lines[a-1:b]);ok=' '.join(quote.split()) in ' '.join(fragment.split())
            elif 'slide' in loc and path.suffix.lower()=='.pptx':ok=evidence_in_shape(path,loc,quote)
            elif 'page' in loc and path.suffix.lower()=='.pdf':
                exe=shutil.which('pdftotext')
                if not exe:raise RuntimeError('pdftotext unavailable for page evidence')
                proc=subprocess.run([exe,'-f',str(loc['page']),'-l',str(loc['page']),str(path),'-'],capture_output=True,timeout=30);ok=proc.returncode==0 and ' '.join(quote.split()) in ' '.join(proc.stdout.decode('utf-8',errors='replace').split())
            else:raise ValueError('Unsupported evidence locator')
            checks.append(check('evidence '+eid,ok,{'locator':loc,'quote_matched':ok}))
        except Exception as ex:checks.append(check('evidence '+eid,False,str(ex)))
    modes=cfg.get('modes',['generate','adapt','edit']);checks.append(check('task mode supported',ir['mode'] in modes,{'mode':ir['mode'],'supported':modes}))
    if cfg.get('require_template') and not ir.get('template') and not (case.get('synthetic') and ir.get('allow_default_template')):checks.append(check('actual template required',False,'Non-synthetic work must declare a supplied template'))
    if ir.get('template'):checks.append(check('template source exists',ir['template'].get('source_id') in sources))
    if ir['mode']=='edit':
        checks.append(check('starting deck declared',ir.get('edit_source_id') in sources));checks.append(check('bounded edits',0<len(ir.get('edits',[]))<=100))
        for e in ir.get('edits',[]):checks.append(check('edit evidence',bool(e.get('evidence_ids')) and all(x in ev for x in e['evidence_ids']),e.get('reason')))
    else:
        slides=ir.get('slides',[]);checks.append(check('nonempty slide plan',bool(slides)))
        ids=[s['id'] for s in slides];checks.append(check('unique slide IDs',len(ids)==len(set(ids))))
        for s in slides:
            refs=s.get('evidence_ids',[])+[x for b in s.get('bullets',[]) if isinstance(b,dict) for x in b.get('evidence_ids',[])]
            scientific=bool(s.get('bullets')) or s.get('role') in {'problem','method','result','conclusion','background'}
            checks.append(check('slide evidence '+s['id'],not scientific or (bool(refs) and all(x in ev for x in refs))))
            if cfg.get('require_notes',True):checks.append(check('slide notes '+s['id'],bool(s.get('notes','').strip())))
        if cfg.get('require_audience'):
            checks.append(check('audience and duration',bool(ir.get('audience',{}).get('role')) and isinstance(ir.get('duration_minutes'),(int,float)) and ir['duration_minutes']>0))
            total=sum(s.get('duration_seconds',0) for s in slides);checks.append(check('all slide timings specified',all(isinstance(s.get('duration_seconds'),(int,float)) and s['duration_seconds']>0 for s in slides)))
            checks.append(check('presentation fits time budget',0<total<=ir.get('duration_minutes',0)*60,{'planned_seconds':total,'budget_seconds':ir.get('duration_minutes',0)*60}))
            bounds=ir.get('slide_count',{});checks.append(check('slide count within brief',len(slides)>=bounds.get('min',1) and len(slides)<=bounds.get('max',len(slides)),{'slides':len(slides),'constraints':bounds}))
            checks.append(check('Q&A/backup included',any(s.get('role') in {'qa','backup'} for s in slides)))
    return checks
def manifest(out):
    return {str(p.relative_to(out)):{'sha256':sha(p),'bytes':p.stat().st_size} for p in sorted(Path(out).rglob('*')) if p.is_file() and p.suffix.lower() in {'.pptx','.pdf','.png'} and p.name not in {'contact_sheet.png'}}
def structural(ir,out,work):
    checks,inv=pe.deck_checks(ir,out);stem=Path(inv.get('deck_name','deck')).stem if False else re.sub(r'[^A-Za-z0-9_.-]+','-',ir.get('output_stem','deck')).strip('.')
    checks+=pe.pdf_checks(out,stem);layout_checks,layout=pe.layout_checks(inv,ir);checks+=layout_checks;dump(Path(out)/'layout_report.json',layout)
    template=Path(out)/'template_report.json'
    if template.is_file():
        report=read(template);checks.append(check('master preserved',report.get('master_count')==inv['master_count'],{'before':report.get('master_count'),'after':inv['master_count']}));checks.append(check('slide size preserved',report.get('slide_width')==inv['slide_width'] and report.get('slide_height')==inv['slide_height']))
    return checks,inv
def review_checks(ir,out,path,inv):
    if not path or not Path(path).is_file():return [check('native semantic and rendered-slide review',False,'Open every rendered slide and pass --review FILE')]
    r=read(path);stem=re.sub(r'[^A-Za-z0-9_.-]+','-',ir.get('output_stem','deck')).strip('.');contact='contact_sheet.png' if stem=='deck' else stem+'_contact_sheet.png'
    checks=[check('review binds PPTX',r.get('presentation_sha256')==sha(Path(out)/(stem+'.pptx'))),check('review binds IR',r.get('ir_sha256')==sha(Path(out)/'presentation_ir.json')),check('review binds PDF',r.get('pdf_sha256')==sha(Path(out)/(stem+'.pdf'))),check('review binds contact sheet',r.get('contact_sheet_sha256')==sha(Path(out)/contact))]
    sem=r.get('semantic_review',{});vis=r.get('visual_review',{});needed={s['id'] for s in ir.get('slides',[])}|{f"slide-{e['slide']}:{e.get('shape_name',e.get('shape_id'))}" for e in ir.get('edits',[])};reviewed={x.get('element_id') for x in sem.get('items',[]) if x.get('status')=='supported'};pages={x.get('slide') for x in vis.get('pages',[]) if x.get('status')=='pass'}
    checks += [check('review semantic coverage',needed<=reviewed,{'required':sorted(needed),'reviewed':sorted(reviewed)}),check('native semantic review',sem.get('status')=='supported' and bool(sem.get('items'))),check('every rendered slide reviewed',set(range(1,len(inv['slides'])+1))<=pages,{'required':len(inv['slides']),'reviewed':sorted(pages)}),check('native visual observations',vis.get('status')=='pass' and all(x.get('observations') for x in vis.get('pages',[]))),check('workorder coverage',r.get('coverage',{}).get('status')=='pass'),check('no blocking review uncertainty',not any(x.get('blocking',True) for x in r.get('uncertainty',[])))]
    dump(Path(out)/'review.json',r);return checks
def run(args,cfg):
    out=Path(args.out).resolve();work=Path(args.work).resolve();case,root,task=load_case(args.case);out.mkdir(parents=True,exist_ok=True);work.mkdir(parents=True,exist_ok=True)
    if out==root or out.is_relative_to(root) or work==root or work.is_relative_to(root):raise ValueError('Work/output must be outside immutable inputs')
    result=skeleton(case)
    if args.command=='prepare':
        result['sources']=index_inputs(case,root,work);inventories=[]
        for s in result['sources']:
            if s['path'].lower().endswith('.pptx') and s['status']!='failed':
                try:inventories.append({'path':s['path'],'inventory':pe.inventory(inside(root,s['path']))})
                except Exception as e:inventories.append({'path':s['path'],'error':str(e)})
        dump(work/'deck_inventories.json',inventories);pr=probe();pr['python_pptx']=importlib.util.find_spec('pptx') is not None;pr['libreoffice']=shutil.which('libreoffice') or shutil.which('soffice');dump(out/'probe.json',pr);result['missing_information'].append({'field':'presentation_ir','reason':'Native Agent must inspect actual sources/template and write slide IR'});write_result(out,result,case,{});return 0
    if args.command=='verify':
        ir=read(out/'presentation_ir.json');result=read(out/'diagnostics.json');result['verification']=[c for c in result['verification'] if c.get('stage')=='build'];result['verification']+=audit(ir,root,case,cfg);struct,inv=structural(ir,out,work);result['verification']+=struct
        for n,m in manifest(out).items():result['verification'].append(check('artifact integrity '+n,sha(out/n)==m['sha256']))
        result['verification']+=review_checks(ir,out,args.review,inv)
    else:
        if not args.ir:raise ValueError('build requires native-Agent --ir')
        ir=read(args.ir)
        if ir.get('case_id') is not None and ir['case_id']!=case.get('case_id'):raise ValueError('IR case mismatch')
        result.update(sources=ir.get('sources',[]),evidence=ir.get('evidence',[]),uncertainty=ir.get('uncertainty',[]));result['verification']=audit(ir,root,case,cfg)
        if any(c['result']=='fail' for c in result['verification']):result['case_status']='blocked';write_result(out,result,case,ir);return 2
        dump(out/'presentation_ir.json',ir);dump(work/'presentation_ir.json',ir);generated=pe.apply_edits(ir,root,out) if ir['mode']=='edit' else pe.generate(ir,root,out);deck=generated['deck'];result['verification']+=generated['checks'];result['change_log']=generated['changes']
        rendered=pe.render(deck,out,work,deck.stem);result['verification'] += [check('actual slide renderer completed',True,rendered['renderer'])]
        if ir['mode']=='edit':before=pe.render(out/'original.pptx',out,work,'before')
        struct,inv=structural(ir,out,work);result['verification']+=struct;stem=deck.stem;contact='contact_sheet.png' if stem=='deck' else stem+'_contact_sheet.png'
        result['artifact']={'presentation':deck.name,'pdf':stem+'.pdf','preview':rendered['previews'][0],'previews':rendered['previews'],'contact_sheet':contact,'speaker_notes':'embedded in PPTX notes slides','edit_audit':'edit_audit.json' if ir['mode']=='edit' else None}
        if ir['mode']=='edit':result['artifact']['before_pdf']='original.pdf';result['artifact']['before_contact_sheet']='before_contact_sheet.png';result['edit_audit']='edit_audit.json'
        result['slides']=[{'slide':i,'layout':s['layout'],'title':next((x['text'] for x in s['shapes'] if 'Title' in x['name']),'')} for i,s in enumerate(inv['slides'],1)]
        if ir.get('duration_minutes'):result['timing']={'budget_minutes':ir['duration_minutes'],'planned_seconds':sum(s.get('duration_seconds',0) for s in ir.get('slides',[]))}
        dump(out/'deck_inventory.json',inv);dump(out/'export_report.json',{k:v for k,v in rendered.items() if k not in {'pdf'}});dump(out/'artifact_manifest.json',manifest(out))
        for c in result['verification']:c['stage']='build'
        result['verification']+=review_checks(ir,out,args.review,inv)
    blocks=bool(result['missing_information']) or bool(result['errors']) or any(x.get('blocking',True) for x in result.get('uncertainty',[]));result['case_status']='complete' if not blocks and all(c['result']!='fail' for c in result['verification']) else 'incomplete';write_result(out,result,case,ir);return 0 if result['case_status']=='complete' else 1
def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('command',choices=['probe','prepare','build','verify']);p.add_argument('--case',default='/input/case.json');p.add_argument('--work',default='/app/work');p.add_argument('--out',default='/app/output');p.add_argument('--ir');p.add_argument('--review');args=p.parse_args();start=time.perf_counter();out=Path(args.out);out.mkdir(parents=True,exist_ok=True);cfg=config()
    try:
        if args.command=='probe':pr=probe();pr['python_pptx']=importlib.util.find_spec('pptx') is not None;pr['libreoffice']=shutil.which('libreoffice') or shutil.which('soffice');dump(out/'probe.json',pr);code=0
        else:code=run(args,cfg)
    except Exception as e:
        case={}
        try:case=read(args.case)
        except Exception:pass
        r=skeleton(case);r.update(case_status='failed',errors=[{'type':type(e).__name__,'message':str(e)}]);r['parse']['status']='failed';write_result(out,r,case,{});code=2
    hist=read(out/'run_history.json') if (out/'run_history.json').is_file() else [];hist.append({'utc':datetime.datetime.now(datetime.timezone.utc).isoformat(),'argv':sys.argv,'seconds':time.perf_counter()-start,'exit_code':code});dump(out/'run_history.json',hist);print(json.dumps({'command':args.command,'seconds':round(time.perf_counter()-start,3),'exit_code':code}));raise SystemExit(code)
if __name__=='__main__':main()
